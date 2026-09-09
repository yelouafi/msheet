// @vitest-environment jsdom
import {cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Shared chart panel must not load the legacy store.");});
import {SpreadsheetEngine} from "@msheet/workbook";
import {SpreadsheetSession, createWorkbookSession, prepareWorkbookChartReferenceCommand, getWorkbookChartPanelReadModel,
  formatWorkbookChartReference, resolveWorkbookChartReferenceInput, type WorkbookChartReferenceDraft} from "@msheet/session";
import {ChartEditorPanelView} from "../ChartEditorPanelView";
import type {ChartEditorActions, ChartEditorSelectionSnapshot} from "../use-chart-editor-model";
import {getUiStrings} from "../ui-messages";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
afterEach(cleanup);
it("shows localized read failures and disables protected replacement controls", async () => {
  const session = createWorkbookSession({rows: 1000, cols: 10, calculationLimits: {maxCellReads: 50}}, () => {}), sheetId = "sheet-1", objectId = "object-1";
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Large", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {source: {kind: "range", sheetId,
      orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 999, col: 1}}}}}});
  const selection = {activeSheetId: sheetId, selectionRanges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]};
  const methods = {getCurrentSelection: () => selection, parseSourceRangeText: () => null}, fallback = vi.fn(() => true);
  const actions = new Proxy(methods, {get: (target, key) => key in target ? Reflect.get(target, key) : fallback}) as unknown as ChartEditorActions;
  const props = {actions, selection, selectionService: {capture: () => ({sheetId, ranges: selection.selectionRanges}), restore: vi.fn()},
    onCollapse: vi.fn(), returnFocusToGrid: vi.fn(), displayLanguage: "fr" as const};
  const view = render(<ChartEditorPanelView {...props} model={{actions, viewModel: getWorkbookChartPanelReadModel(session.snapshot(), objectId)}} />);
  expect(view.getByRole("alert").textContent).toBe(getUiStrings("fr").t("chartEditor.dataUnavailable"));
  expect(view.getByTestId("chart-editor-title-input").closest("fieldset")?.disabled).toBe(false);
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects: false}}});
  view.rerender(<ChartEditorPanelView {...props} model={{actions, viewModel: getWorkbookChartPanelReadModel(session.snapshot(), objectId)}} />);
  expect(view.getByTestId("chart-editor-title-input").closest("fieldset")?.disabled).toBe(true);
  view.unmount(); session.dispose();
});
it("submits exact reference text through the replacement session and retains invalid drafts", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1", objectId = "object-1";
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20\nMar\t30");
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {source: {kind: "range", sheetId,
      orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}}}}});
  const selection = {activeSheetId: sheetId, selectionRanges: [{start: {row: 0, col: 0}, end: {row: 3, col: 1}}]};
  const fallback = vi.fn(() => true), legacySubmit = vi.fn(() => {throw Error("Legacy reference command must not run");});
  const methods = {getCurrentSelection: () => selection, setSourceRange: legacySubmit,
    formatSourceRange: (range: Parameters<ChartEditorActions["formatSourceRange"]>[0]) => formatWorkbookChartReference({sheetId, range}),
    parseSourceRangeText: (text: string) => {const parsed = resolveWorkbookChartReferenceInput(session.snapshot().workbook, sheetId, text);
      return parsed.ok ? parsed.reference.range ?? null : null;}};
  const actions = new Proxy(methods, {get: (target, key) => key in target ? Reflect.get(target, key) : fallback}) as unknown as ChartEditorActions;
  const submit = vi.fn(async (draft: WorkbookChartReferenceDraft) => {
    const prepared = prepareWorkbookChartReferenceCommand(session.snapshot(), draft);
    return prepared.ok && (await session.execute(prepared.command)).status === "committed";
  });
  const read = getWorkbookChartPanelReadModel(session.snapshot(), objectId)!;
  const highlight = vi.fn(session.setChartReference);
  const view = render(<ChartEditorPanelView model={{actions, viewModel: read, referenceCommands: {submit, highlight}}} selection={selection}
    selectionService={{capture: () => ({sheetId, ranges: selection.selectionRanges}), restore: vi.fn()}} onCollapse={vi.fn()} returnFocusToGrid={vi.fn()} />);
  const field = view.getByTestId("chart-editor-source-range-input");
  fireEvent.focus(field); fireEvent.change(field, {target: {value: "A1:B2,A4:B4"}}); fireEvent.keyDown(field, {key: "Enter"});
  expect(highlight).toHaveBeenCalledWith({objectId, draft: {sheetId, text: "A1:B2,A4:B4", target: {kind: "source"}}});
  await waitFor(() => expect(session.snapshot().workbook.chartData(objectId)!.series[0].points.map(point => point.y.numericValue)).toEqual([10, 30]));
  expect(submit).toHaveBeenCalledWith({objectId, sheetId, text: "A1:B2,A4:B4", target: {kind: "source"}});
  expect(legacySubmit).not.toHaveBeenCalled();
  await waitFor(() => expect(view.getByTestId("chart-editor-panel").getAttribute("aria-busy")).toBe("false"));
  const before = session.snapshot().workbook;
  fireEvent.focus(field); fireEvent.change(field, {target: {value: "A1,,A4"}}); fireEvent.keyDown(field, {key: "Enter"});
  await waitFor(() => expect(field.getAttribute("aria-invalid")).toBe("true"));
  expect(session.snapshot().workbook).toBe(before); view.unmount();
  expect(session.snapshot().chartReference).toBeNull(); session.dispose();
});
it("uses explicit commands, language and selection restoration while range picking loses the selected object", async () => {
  const engine = new SpreadsheetEngine({rows: 20, cols: 10, persistence: null}), session = new SpreadsheetSession(engine);
  const sheetId = session.getState().activeSheetId;
  [["Month", "Sales"], ["Jan", "10"], ["Feb", "20"]].forEach((row, r) => row.forEach((input, col) => engine.setCellInput(sheetId, r, col, input)));
  session.selection.setRange({row: 0, col: 0}, {row: 2, col: 1});
  const object = session.sheetObjects.createChartFromSelection()!;
  const read = session.sheetObjects.getChartEditorReadModel()!;
  let selection: ChartEditorSelectionSnapshot = {activeSheetId: sheetId, selectionRanges: [{start: {row: 0, col: 0}, end: {row: 2, col: 1}}]};
  const calls = new Map<PropertyKey, ReturnType<typeof vi.fn>>();
  const methods = {getCurrentSelection: () => selection, formatSourceRange: session.sheetObjects.formatChartSourceRange.bind(session.sheetObjects),
    parseSourceRangeText: session.sheetObjects.parseChartSourceRangeText.bind(session.sheetObjects)};
  const actions = new Proxy(methods, {get(target, key) {
    if (key in target) return Reflect.get(target, key);
    if (!calls.has(key)) calls.set(key, vi.fn(() => true)); return calls.get(key);
  }}) as ChartEditorActions;
  const captured = {sheetId, ranges: selection.selectionRanges}, capture = vi.fn(() => captured), restore = vi.fn(), focus = vi.fn();
  const props = {selectionService: {capture, restore}, returnFocusToGrid: focus, onCollapse: vi.fn(), displayLanguage: "fr" as const};
  const view = render(<ChartEditorPanelView model={{actions, viewModel: read}} selection={selection} {...props} />);
  expect(view.getByRole("tab", {name: getUiStrings("fr").t("chartEditor.customize")})).toBeTruthy();
  fireEvent.change(view.getByTestId("chart-editor-title-input"), {target: {value: "Forecast"}});
  fireEvent.blur(view.getByTestId("chart-editor-title-input"));
  expect(calls.get("setTitle")).toHaveBeenCalledWith(object.id, "Forecast");
  fireEvent.click(view.getByTestId("chart-editor-source-pick")); expect(capture).toHaveBeenCalledOnce();
  selection = {activeSheetId: "other-sheet", selectionRanges: [{start: {row: 4, col: 0}, end: {row: 6, col: 1}}]};
  view.rerender(<ChartEditorPanelView model={{actions, viewModel: null}} selection={selection} {...props} />);
  expect(view.getByTestId("chart-editor-panel")).toBeTruthy();
  fireEvent.keyDown(document, {key: "Escape"});
  await waitFor(() => expect(restore).toHaveBeenCalledWith(captured));
  expect(calls.get("selectObject")).toHaveBeenCalledWith(object.id);
  view.unmount();
});

it.each(["success", "rejected", "false", "revised", "replaced", "referenceReplaced", "cancelled", "unmounted"] as const)("handles a deferred range command: %s", async (outcome) => {
  const engine = new SpreadsheetEngine({rows: 20, cols: 10, persistence: null});
  const session = new SpreadsheetSession(engine);
  const sheetId = session.getState().activeSheetId;
  engine.setCellInput(sheetId, 0, 0, "Sales");
  engine.setCellInput(sheetId, 1, 0, "10");
  session.selection.setRange({row: 0, col: 0}, {row: 1, col: 0});
  session.sheetObjects.createChartFromSelection();
  const read = session.sheetObjects.getChartEditorReadModel()!;
  let selection = {activeSheetId: sheetId, selectionRanges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}]};
  let resolve!: (value: boolean) => void, reject!: (error: Error) => void;
  const result = new Promise<boolean>((yes, no) => {resolve = yes; reject = no;});
  const submit = vi.fn(() => result), selectObject = vi.fn(() => true);
  const methods = {
    getCurrentSelection: () => selection,
    formatSourceRange: session.sheetObjects.formatChartSourceRange.bind(session.sheetObjects),
    parseSourceRangeText: session.sheetObjects.parseChartSourceRangeText.bind(session.sheetObjects),
    setSourceRange: submit, selectObject,
  };
  const fallback = vi.fn(() => true);
  const actions = new Proxy(methods, {get: (target, key) => key in target ? Reflect.get(target, key) : fallback}) as unknown as import("../ChartEditorPanelView").ChartEditorPanelModel["actions"];
  const restore = vi.fn(), captured = {sheetId, ranges: selection.selectionRanges};
  const props = {model: {actions, viewModel: read, ...(outcome === "referenceReplaced" ? {referenceCommands: {submit}} : {})},
    selectionService: {capture: () => captured, restore}, returnFocusToGrid: vi.fn(), onCollapse: vi.fn()};
  const view = render(<ChartEditorPanelView {...props} selection={selection} />);
  fireEvent.click(view.getByTestId("chart-editor-source-pick"));
  selection = {activeSheetId: sheetId, selectionRanges: [{start: {row: 0, col: 0}, end: {row: 3, col: 0}}]};
  view.rerender(<ChartEditorPanelView {...props} selection={selection} />);
  fireEvent.click(view.getByTestId("chart-editor-source-pick"));
  fireEvent.click(view.getByTestId("chart-editor-source-pick"));
  expect(submit).toHaveBeenCalledOnce();
  expect(restore).not.toHaveBeenCalled();
  expect(view.getByTestId("chart-editor-panel").getAttribute("aria-busy")).toBe("true");
  if (outcome === "cancelled") {
    fireEvent.keyDown(document, {key: "Escape"});
    expect(restore).toHaveBeenCalledOnce();
    restore.mockClear(); selectObject.mockClear();
  }
  if (outcome === "revised") fireEvent.change(view.getByTestId("chart-editor-source-range-input"), {target: {value: "A1:A7"}});
  if (outcome === "replaced") view.rerender(<ChartEditorPanelView {...props} model={{viewModel: read, actions: new Proxy(actions, {})}} selection={selection} />);
  if (outcome === "referenceReplaced") view.rerender(<ChartEditorPanelView {...props} model={{...props.model, referenceCommands: {submit}}} selection={selection} />);
  if (outcome === "unmounted") view.unmount();
  if (outcome === "rejected") reject(new Error("Admission failed")); else resolve(outcome !== "false");
  await result.catch(() => {});
  if (outcome === "success") {
    await waitFor(() => expect(restore).toHaveBeenCalledWith(captured));
  } else if (outcome === "rejected" || outcome === "false") {
    await waitFor(() => expect(view.getByTestId("chart-editor-source-range-input").getAttribute("aria-invalid")).toBe("true"));
    expect(restore).not.toHaveBeenCalled();
    submit.mockReturnValue(Promise.resolve(true));
    fireEvent.click(view.getByTestId("chart-editor-source-pick"));
    await waitFor(() => expect(restore).toHaveBeenCalledWith(captured));
    expect(submit).toHaveBeenCalledTimes(2);
  } else {
    await new Promise((done) => setTimeout(done, 0));
    expect(restore).not.toHaveBeenCalled();
    expect(selectObject).not.toHaveBeenCalled();
    if (outcome === "revised") expect((view.getByTestId("chart-editor-source-range-input") as HTMLInputElement).value).toBe("A1:A7");
  }
});

it.each(["move", "remove"] as const)("waits before updating expanded series after %s and catches command rejection", async (kind) => {
  const engine = new SpreadsheetEngine({rows: 20, cols: 10, persistence: null});
  const session = new SpreadsheetSession(engine), sheetId = session.getState().activeSheetId;
  [["Month", "Sales", "Costs"], ["Jan", "10", "5"], ["Feb", "20", "8"]].forEach((row, r) => row.forEach((value, col) => engine.setCellInput(sheetId, r, col, value)));
  session.selection.setRange({row: 0, col: 0}, {row: 2, col: 2});
  session.sheetObjects.createChartFromSelection();
  const read = session.sheetObjects.getChartEditorReadModel()!;
  const selection = {activeSheetId: sheetId, selectionRanges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]};
  let resolve!: (value: boolean) => void, reject!: (reason: Error) => void;
  const deferred = () => new Promise<boolean>((yes, no) => {resolve = yes; reject = no;});
  let result = deferred();
  const command = vi.fn(() => result);
  const titleCommand = vi.fn(() => true);
  const methods = {getCurrentSelection: () => selection,
    formatSourceRange: session.sheetObjects.formatChartSourceRange.bind(session.sheetObjects),
    parseSourceRangeText: session.sheetObjects.parseChartSourceRangeText.bind(session.sheetObjects),
    setTitle: titleCommand,
    [kind === "move" ? "moveSeries" : "removeSeries"]: command};
  const fallback = vi.fn(() => true);
  const actions = new Proxy(methods, {get: (target, key) => key in target ? Reflect.get(target, key) : fallback}) as unknown as import("../ChartEditorPanelView").ChartEditorPanelModel["actions"];
  const view = render(<ChartEditorPanelView model={{actions, viewModel: read}} selection={selection}
    selectionService={{capture: () => ({sheetId, ranges: selection.selectionRanges}), restore: vi.fn()}}
    returnFocusToGrid={vi.fn()} onCollapse={vi.fn()} />);
  fireEvent.click(view.getByTestId("chart-editor-series-toggle-0"));
  const button = () => view.getByTestId(`chart-editor-series-${kind === "move" ? "down" : "remove"}-0`);
  fireEvent.click(button()); fireEvent.click(button());
  expect(command).toHaveBeenCalledOnce();
  expect(view.getByTestId("chart-editor-series-toggle-0").getAttribute("aria-expanded")).toBe("true");
  reject(new Error("Write failed"));
  await waitFor(() => expect(view.getByRole("alert").textContent).toContain("could not be saved"));
  expect(view.getByTestId("chart-editor-series-toggle-0").getAttribute("aria-expanded")).toBe("true");
  result = deferred();
  fireEvent.click(button());
  resolve(true);
  await waitFor(() => expect(view.getByTestId("chart-editor-series-toggle-0").getAttribute("aria-expanded")).toBe("false"));
  expect(view.queryByRole("alert")).toBeNull();
  if (kind === "move") {
    expect(view.getByTestId("chart-editor-series-toggle-1").getAttribute("aria-expanded")).toBe("true");
    titleCommand.mockImplementationOnce(() => {throw new Error("No write access");});
    fireEvent.change(view.getByTestId("chart-editor-title-input"), {target: {value: "Forecast"}});
    fireEvent.blur(view.getByTestId("chart-editor-title-input"));
    expect(view.getByRole("alert")).toBeTruthy();
    fireEvent.blur(view.getByTestId("chart-editor-title-input"));
    expect(view.queryByRole("alert")).toBeNull();
    expect(titleCommand).toHaveBeenCalledTimes(2);
  }
});
