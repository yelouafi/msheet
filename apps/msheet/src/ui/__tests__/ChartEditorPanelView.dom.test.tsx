// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/session", () => {throw new Error("Chart panel must use the current session entry point.");});
import {createWorkbookSession, prepareWorkbookChartReferenceCommand, getWorkbookChartPanelReadModel,
  formatWorkbookChartReference, resolveWorkbookChartReferenceInput, type WorkbookChartReferenceDraft} from "@msheet/session/runtime";
import {ChartEditorPanelView} from "../ChartEditorPanelView";
const idleReferenceCommands = {submit: () => false, highlight: () => {}};
import type {ChartEditorActions} from "../chart-editor-contract";
import {getUiStrings} from "../ui-messages";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
const fixtureSessions: ReturnType<typeof createWorkbookSession>[] = [];
afterEach(() => {cleanup(); for (const session of fixtureSessions.splice(0)) session.dispose();});
async function chartFixture(rows: string[][]) {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1", objectId = "object-1";
  fixtureSessions.push(session);
  expect((await session.pasteText(rows.map(row => row.join("\t")).join("\n"))).status).toBe("committed");
  expect((await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {source: {kind: "range", sheetId, orientation: "columns",
      range: {start: {row: 0, col: 0}, end: {row: rows.length - 1, col: rows[0].length - 1}}}}}})).status).toBe("committed");
  const read = getWorkbookChartPanelReadModel(session.snapshot(), objectId);
  expect(read).not.toBeNull();
  return {session, sheetId, object: {id: objectId}, read: read!,
    formatSourceRange: (range: Parameters<ChartEditorActions["formatSourceRange"]>[0]) => formatWorkbookChartReference({sheetId, range}),
    parseSourceRangeText: (text: string) => {
      const parsed = resolveWorkbookChartReferenceInput(session.snapshot().workbook, sheetId, text);
      return parsed.ok ? parsed.reference.range ?? null : null;
    }};
}
it("shows localized read failures and disables protected replacement controls", async () => {
  const session = createWorkbookSession({rows: 1000, cols: 10, calculationLimits: {maxCellReads: 50}}, () => {}), sheetId = "sheet-1", objectId = "object-1";
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Large", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {source: {kind: "range", sheetId,
      orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 999, col: 1}}}}}});
  const selection = {activeSheetId: sheetId, selectionRanges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]};
  const methods = {getCurrentSelection: () => selection, parseSourceRangeText: () => null}, fallback = vi.fn(() => true);
  const actions = new Proxy(methods, {get: (target, key) => key in target ? Reflect.get(target, key) : fallback}) as unknown as ChartEditorActions;
  const props = {actions, picker: session, onCollapse: vi.fn(), returnFocusToGrid: vi.fn(), displayLanguage: "fr" as const};
  const view = render(<ChartEditorPanelView {...props} model={{referenceCommands: idleReferenceCommands, actions, viewModel: getWorkbookChartPanelReadModel(session.snapshot(), objectId)}} />);
  expect(view.getByRole("alert").textContent).toBe(getUiStrings("fr").t("chartEditor.dataUnavailable"));
  expect(view.getByTestId("chart-editor-title-input").closest("fieldset")?.disabled).toBe(false);
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects: false}}});
  view.rerender(<ChartEditorPanelView {...props} model={{referenceCommands: idleReferenceCommands, actions, viewModel: getWorkbookChartPanelReadModel(session.snapshot(), objectId)}} />);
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
    // The editor contract: an unusable reference rejects; resolved false means unchanged.
    if (!prepared.ok) throw new Error(prepared.code);
    return (await session.execute(prepared.command)).status === "committed";
  });
  const read = getWorkbookChartPanelReadModel(session.snapshot(), objectId)!;
  const highlight = vi.fn(session.setChartReference);
  const view = render(<ChartEditorPanelView model={{actions, viewModel: read, referenceCommands: {submit, highlight}}} picker={session}
    onCollapse={vi.fn()} returnFocusToGrid={vi.fn()} />);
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
it("uses explicit commands and language, and Escape restores the selection and chart even after the read model is lost", async () => {
  const {session, sheetId, object, read, formatSourceRange, parseSourceRangeText} = await chartFixture(
    [["Month", "Sales"], ["Jan", "10"], ["Feb", "20"]]);
  const prior = {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 1}}]};
  session.select(sheetId, prior);
  expect(session.selectSheetObject(object.id)).toBe(true);
  const calls = new Map<PropertyKey, ReturnType<typeof vi.fn>>();
  const methods = {getCurrentSelection: () => ({activeSheetId: sheetId, selectionRanges: [...prior.ranges]}), formatSourceRange,
    parseSourceRangeText};
  const actions = new Proxy(methods, {get(target, key) {
    if (key in target) return Reflect.get(target, key);
    if (!calls.has(key)) calls.set(key, vi.fn(() => true)); return calls.get(key);
  }}) as ChartEditorActions;
  const props = {picker: session, returnFocusToGrid: vi.fn(), onCollapse: vi.fn(), displayLanguage: "fr" as const};
  const view = render(<ChartEditorPanelView model={{actions, viewModel: read, referenceCommands: idleReferenceCommands}} {...props} />);
  expect(view.getByRole("tab", {name: getUiStrings("fr").t("chartEditor.customize")})).toBeTruthy();
  fireEvent.change(view.getByTestId("chart-editor-title-input"), {target: {value: "Forecast"}});
  fireEvent.blur(view.getByTestId("chart-editor-title-input"));
  expect(calls.get("setTitle")).toHaveBeenCalledWith(object.id, "Forecast");
  fireEvent.click(view.getByTestId("chart-editor-source-pick"));
  expect(session.snapshot().referencePick).toMatchObject({targetId: `chart:${object.id}:source`, ownerSheetId: sheetId});
  await act(async () => {await session.createSheet("Other");});
  session.select("sheet-2", {activeCell: {row: 4, col: 0}, ranges: [{start: {row: 4, col: 0}, end: {row: 6, col: 1}}]});
  view.rerender(<ChartEditorPanelView model={{actions, viewModel: null, referenceCommands: idleReferenceCommands}} {...props} />);
  expect(view.getByTestId("chart-editor-panel")).toBeTruthy();
  expect((view.getByTestId("chart-editor-source-range-input") as HTMLInputElement).value).toBe("Other!A5:B7");
  fireEvent.keyDown(document, {key: "Escape"});
  expect(session.snapshot()).toMatchObject({activeSheetId: sheetId, selection: prior, selectedSheetObjectId: object.id, referencePick: null});
  expect(calls.has("setSourceRange")).toBe(false);
  view.unmount();
});

it.each(["success", "rejected", "false", "revised", "replaced", "referenceReplaced", "cancelled", "unmounted"] as const)("handles a deferred picked range command: %s", async (outcome) => {
  const {session, sheetId, read, formatSourceRange, parseSourceRangeText} = await chartFixture([["Sales"], ["10"]]);
  const prior = {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}]};
  session.select(sheetId, prior);
  let resolve!: (value: boolean) => void, reject!: (error: Error) => void;
  const result = new Promise<boolean>((yes, no) => {resolve = yes; reject = no;});
  const submit = vi.fn(() => result);
  const methods = {getCurrentSelection: () => ({activeSheetId: sheetId, selectionRanges: [...prior.ranges]}), formatSourceRange, parseSourceRangeText};
  const fallback = vi.fn(() => true);
  const actions = new Proxy(methods, {get: (target, key) => key in target ? Reflect.get(target, key) : fallback}) as unknown as import("../ChartEditorPanelView").ChartEditorPanelModel["actions"];
  const props = {model: {actions, viewModel: read, referenceCommands: {submit, highlight: vi.fn()}}, picker: session, returnFocusToGrid: vi.fn(), onCollapse: vi.fn()};
  const view = render(<ChartEditorPanelView {...props} />);
  const field = () => view.getByTestId("chart-editor-source-range-input") as HTMLInputElement;
  fireEvent.click(view.getByTestId("chart-editor-source-pick"));
  act(() => session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 3, col: 0}}]}));
  expect(field().value).toBe("A1:A4");
  fireEvent.click(view.getByTestId("chart-editor-source-pick"));
  expect(submit).toHaveBeenCalledExactlyOnceWith({objectId: read.objectId, sheetId, text: "A1:A4", target: {kind: "source"}});
  // The pick ends at commit: the selection is restored while the command is still running.
  expect(session.snapshot()).toMatchObject({activeSheetId: sheetId, selection: prior, referencePick: null});
  expect(field().value).toBe("A1:A4");
  expect(view.getByTestId("chart-editor-panel").getAttribute("aria-busy")).toBe("true");
  if (outcome === "cancelled") fireEvent.keyDown(field(), {key: "Escape"});
  if (outcome === "revised") fireEvent.change(field(), {target: {value: "A1:A7"}});
  if (outcome === "replaced") view.rerender(<ChartEditorPanelView {...props} model={{...props.model, actions: new Proxy(actions, {})}} />);
  if (outcome === "referenceReplaced") view.rerender(<ChartEditorPanelView {...props} model={{...props.model, referenceCommands: {submit, highlight: props.model.referenceCommands.highlight}}} />);
  if (outcome === "unmounted") view.unmount();
  if (outcome === "rejected") reject(new Error("Admission failed")); else resolve(outcome !== "false");
  await result.catch(() => {});
  if (outcome === "unmounted") {expect(session.snapshot().referencePick).toBeNull(); return;}
  if (outcome === "success" || outcome === "false" || outcome === "cancelled") {
    // A resolved false is an unchanged (equivalent) reference: it settles like a success, never as invalid.
    await waitFor(() => expect(field().value).toBe(read.sourceRangeText));
    expect(field().getAttribute("aria-invalid")).not.toBe("true");
  } else if (outcome === "rejected") {
    await waitFor(() => expect(field().getAttribute("aria-invalid")).toBe("true"));
    expect(field().value).toBe("A1:A4");
    submit.mockReturnValue(Promise.resolve(true));
    fireEvent.click(view.getByTestId("chart-editor-source-pick"));
    act(() => session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}]}));
    fireEvent.keyDown(document, {key: "Enter"});
    expect(submit).toHaveBeenLastCalledWith({objectId: read.objectId, sheetId, text: "A1:A3", target: {kind: "source"}});
    await waitFor(() => expect(field().getAttribute("aria-invalid")).not.toBe("true"));
    expect(submit).toHaveBeenCalledTimes(2);
  } else {
    // A revised draft or a replaced editor ignores the old settlement and keeps the text.
    await new Promise((done) => setTimeout(done, 0));
    expect(field().value).toBe(outcome === "revised" ? "A1:A7" : "A1:A4");
    expect(field().getAttribute("aria-invalid")).not.toBe("true");
  }
  expect(session.snapshot()).toMatchObject({activeSheetId: sheetId, selection: prior, referencePick: null});
});

it.each(["move", "remove"] as const)("waits before updating expanded series after %s and catches command rejection", async (kind) => {
  const {session, sheetId, read, formatSourceRange, parseSourceRangeText} = await chartFixture(
    [["Month", "Sales", "Costs"], ["Jan", "10", "5"], ["Feb", "20", "8"]]);
  const selection = {activeSheetId: sheetId, selectionRanges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]};
  let resolve!: (value: boolean) => void, reject!: (reason: Error) => void;
  const deferred = () => new Promise<boolean>((yes, no) => {resolve = yes; reject = no;});
  let result = deferred();
  const command = vi.fn(() => result);
  const titleCommand = vi.fn(() => true);
  const methods = {getCurrentSelection: () => selection,
    formatSourceRange,
    parseSourceRangeText,
    setTitle: titleCommand,
    [kind === "move" ? "moveSeries" : "removeSeries"]: command};
  const fallback = vi.fn(() => true);
  const actions = new Proxy(methods, {get: (target, key) => key in target ? Reflect.get(target, key) : fallback}) as unknown as import("../ChartEditorPanelView").ChartEditorPanelModel["actions"];
  const view = render(<ChartEditorPanelView model={{actions, viewModel: read, referenceCommands: idleReferenceCommands}} picker={session}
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

it("retains an edited title across unrelated read-model publications before blur", async () => {
  const {session, sheetId, read, formatSourceRange, parseSourceRangeText} = await chartFixture([["Month", "Sales"], ["Jan", "10"]]);
  const setTitle = vi.fn(() => true);
  const actions = new Proxy({formatSourceRange, parseSourceRangeText, setTitle}, {get(target, key) {
    return key in target ? Reflect.get(target, key) : () => true;
  }}) as unknown as ChartEditorActions;
  const props = {selection: {activeSheetId: sheetId, selectionRanges: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}]},
    picker: session, onCollapse: vi.fn(), returnFocusToGrid: vi.fn()};
  const panel = (viewModel: typeof read) => <ChartEditorPanelView model={{actions, viewModel, referenceCommands: idleReferenceCommands}} {...props} />;
  const view = render(panel(read));
  const input = view.getByTestId("chart-editor-title-input") as HTMLInputElement;
  fireEvent.change(input, {target: {value: "Sales Mix"}});
  view.rerender(panel({...read}));
  expect(input.value).toBe("Sales Mix");
  fireEvent.keyDown(input, {key: "Enter"});
  view.rerender(panel({...read}));
  expect(input.value).toBe("Sales Mix");
  view.rerender(panel({...read, title: "Sales Mix"}));
  fireEvent.blur(input);
  expect(setTitle.mock.calls).toEqual([[read.objectId, "Sales Mix"]]);
  view.rerender(panel({...read, title: "External rename"}));
  expect(input.value).toBe("External rename");
});

it("uses the dedicated PivotChart conversion command and honors conversion availability", async () => {
  const {session, sheetId, object, read, formatSourceRange, parseSourceRangeText} = await chartFixture([["Month", "Sales"], ["Jan", "10"]]);
  const convertPivotChart = vi.fn(() => true), selection = {activeSheetId: sheetId, selectionRanges: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}]};
  const methods = {convertPivotChart, getCurrentSelection: () => selection, formatSourceRange, parseSourceRangeText};
  const actions = new Proxy(methods, {get: (target, key) => key in target ? Reflect.get(target, key) : vi.fn(() => true)}) as unknown as ChartEditorActions;
  const props = {picker: session, onCollapse: vi.fn(), returnFocusToGrid: vi.fn()};
  const model = {actions, referenceCommands: idleReferenceCommands, viewModel: {...read, isPivotChart: true, canConvertPivotChart: true}};
  const view = render(<ChartEditorPanelView {...props} model={model} />);
  fireEvent.click(view.getByTestId("pivot-chart-convert"));
  await waitFor(() => expect(convertPivotChart).toHaveBeenCalledExactlyOnceWith(object.id));
  view.rerender(<ChartEditorPanelView {...props} model={{...model, viewModel: {...model.viewModel, canConvertPivotChart: false}}} />);
  expect((view.getByTestId("pivot-chart-convert") as HTMLButtonElement).disabled).toBe(true);
  fireEvent.click(view.getByTestId("pivot-chart-convert")); expect(convertPivotChart).toHaveBeenCalledOnce();
});

it("settles a synchronously unchanged reference instead of marking it invalid", async () => {
  const {session, sheetId, read, formatSourceRange, parseSourceRangeText} = await chartFixture([["Month", "Sales"], ["Jan", "10"]]);
  const selection = {activeSheetId: sheetId, selectionRanges: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}]};
  const actions = new Proxy({formatSourceRange, parseSourceRangeText, getCurrentSelection: () => selection}, {get(target, key) {
    return key in target ? Reflect.get(target, key) : () => true;
  }}) as unknown as ChartEditorActions;
  const submitted: string[] = [];
  const referenceCommands = {submit: (draft: WorkbookChartReferenceDraft) => {submitted.push(draft.text); return false;}, highlight: () => {}};
  const view = render(<ChartEditorPanelView model={{actions, viewModel: read, referenceCommands}}
    picker={session} onCollapse={vi.fn()} returnFocusToGrid={vi.fn()} />);
  const field = view.getByTestId("chart-editor-source-range-input") as HTMLInputElement;
  fireEvent.focus(field); fireEvent.change(field, {target: {value: "$A$1:$B$2"}}); fireEvent.keyDown(field, {key: "Enter"});
  expect(submitted).toEqual(["$A$1:$B$2"]);
  expect(field.getAttribute("aria-invalid")).not.toBe("true");
  expect(field.value).toBe(read.sourceRangeText);
});
