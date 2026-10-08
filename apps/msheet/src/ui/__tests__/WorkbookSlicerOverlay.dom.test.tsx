// @vitest-environment jsdom
import {cleanup, fireEvent, render, waitFor, within, act} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {useSyncExternalStore} from "react";
import {createWorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "@msheet/renderer";
import {synchronousPivotComputationExecutor, type PivotComputationExecutor} from "@msheet/pivot";
import {WorkbookSlicerOverlay} from "../WorkbookSlicerOverlay";
afterEach(() => {cleanup(); vi.unstubAllGlobals();});
async function fixture(pivotComputationExecutor?: PivotComputationExecutor) {
  const runtime = createWorkbookSession({rows: 20, cols: 15, pivotComputationExecutor}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"}]});
  const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0}, definition,
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"}})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.create", name: "Other", sheetId: "sheet-2", anchor: {row: 8, col: 0}, definition, source: {kind: "existing", sourceId: "pivot-source-1"}})).status).toBe("committed");
  expect((await runtime.execute({kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Amounts", zIndex: 0,
    anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: ["pivot-1", "pivot-2"]}}})).status).toBe("committed");
  return runtime;
}

it("filters by clicking, supports modifier toggles, clears and restores grid focus", async () => {
  const session = await fixture(), focus = vi.fn();
  function Host() {
    const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
    const frame = createWorkbookGridFrame(snapshot, {width: 800, height: 450, scrollLeft: 0, scrollTop: 0});
    return <WorkbookSlicerOverlay frame={frame} applyAnchor={command => session.execute(command).then(() => {})} model={frame.slicers} dispatchCommand={command => {void session.execute(command);}}
      selectObject={id => session.selectSheetObject(id)} returnFocusToGrid={focus} />;
  }
  const view = render(<Host />);
  expect(view.getByText("All items")).toBeTruthy();
  fireEvent.click(view.getByRole("button", {name: "3"}));
  await waitFor(() => expect(view.getByRole("button", {name: "7"}).getAttribute("aria-pressed")).toBe("false"));
  expect(view.getByText("1 of 2 selected")).toBeTruthy();
  fireEvent.click(view.getByRole("button", {name: "7"}), {ctrlKey: true});
  await waitFor(() => expect(view.getByRole("button", {name: "7"}).getAttribute("aria-pressed")).toBe("true"));
  fireEvent.click(view.getByRole("button", {name: "Clear slicer filter"}));
  await waitFor(() => expect((view.getByRole("button", {name: "Clear slicer filter"}) as HTMLButtonElement).disabled).toBe(true));
  expect(view.getByText("All items")).toBeTruthy();
  fireEvent.keyDown(view.getByRole("button", {name: "3"}), {key: "Escape"});
  expect(focus).toHaveBeenCalledOnce();
  session.dispose();
});

it("moves and resizes from the header without turning member clicks into gestures", async () => {
  vi.stubGlobal("PointerEvent", class extends MouseEvent {
    readonly pointerId: number;
    constructor(type: string, init: PointerEventInit = {}) {super(type, init); this.pointerId = init.pointerId ?? 1;}
  });
  const session = await fixture();
  function Host() {
    const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
    const frame = createWorkbookGridFrame(snapshot, {width: 800, height: 450, scrollLeft: 0, scrollTop: 0});
    return <WorkbookSlicerOverlay frame={frame} applyAnchor={command => session.execute(command).then(() => {})} model={frame.slicers}
      dispatchCommand={command => {void session.execute(command);}} selectObject={id => session.selectSheetObject(id)} returnFocusToGrid={() => {}} />;
  }
  const view = render(<Host />), root = view.getByTestId("workbook-slicer-object-1");
  fireEvent.pointerDown(view.getByTestId("workbook-slicer-drag-object-1"), {button: 0, pointerId: 1, clientX: 320, clientY: 15});
  fireEvent.pointerMove(root, {pointerId: 1, clientX: 370, clientY: 39});
  expect(root.style.left).toBe("350px");
  fireEvent.pointerUp(root, {pointerId: 1, clientX: 370, clientY: 39});
  await waitFor(() => expect(session.snapshot().workbook.object("object-1")?.anchor.cell.row).toBe(1));
  fireEvent.pointerDown(view.getByTestId("workbook-slicer-resize-object-1-se"), {button: 0, pointerId: 2, clientX: 550, clientY: 124});
  fireEvent.pointerMove(root, {pointerId: 2, clientX: 600, clientY: 154});
  fireEvent.pointerUp(root, {pointerId: 2, clientX: 600, clientY: 154});
  await waitFor(() => expect(session.snapshot().workbook.object("object-1")?.anchor.width).toBe(250));
  const before = session.snapshot().workbook.object("object-1")?.anchor;
  fireEvent.pointerDown(view.getByRole("button", {name: "3"}), {button: 0, pointerId: 3, clientX: 370, clientY: 70});
  fireEvent.pointerMove(root, {pointerId: 3, clientX: 400, clientY: 100});
  fireEvent.pointerUp(root, {pointerId: 3, clientX: 400, clientY: 100});
  expect(session.snapshot().workbook.object("object-1")?.anchor).toEqual(before);
  session.dispose();
});

it("shows filtering and failures on the initiating slicer across remounts, then clears feedback on retry", async () => {
  const gate = {hold: false, reject: null as ((error: unknown) => void) | null};
  const session = await fixture({execute(...args) {
    const computation = synchronousPivotComputationExecutor.execute(...args);
    const release = gate.hold ? new Promise<void>((_, reject) => {gate.reject = reject;}) : Promise.resolve();
    return {...computation, result: Promise.all([computation.result, release]).then(([result]) => result)};
  }});
  try {
    const object = session.snapshot().workbook.object("object-1")!;
    if (object.kind !== "slicer") throw Error("Expected slicer");
    expect(await session.execute({kind: "slicer.create", definition: {sheetId: object.sheetId, slicer: object.slicer, zIndex: 1, name: "Other amounts",
      anchor: {...object.anchor, cell: {row: 0, col: 6}}}})).toMatchObject({status: "committed"});
    function Host() {
      const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
      const frame = createWorkbookGridFrame(snapshot, {width: 1000, height: 450, scrollLeft: 0, scrollTop: 0});
      return <WorkbookSlicerOverlay frame={frame} model={frame.slicers} displayLanguage="en"
        applyAnchor={command => session.execute(command).then(() => {})} dispatchCommand={command => {void session.execute(command);}}
        selectObject={id => session.selectSheetObject(id)} returnFocusToGrid={() => {}} />;
    }
    let view = render(<Host />);
    const before = session.snapshot(); gate.hold = true;
    fireEvent.click(within(view.getByRole("group", {name: "Amounts"})).getByRole("button", {name: "3"}));
    expect(view.getByRole("group", {name: "Amounts"}).getAttribute("aria-busy")).toBe("true");
    expect(within(view.getByRole("group", {name: "Amounts"})).getByRole("status").textContent).toBe("Filtering…");
    expect(within(view.getByRole("group", {name: "Other amounts"})).getByRole("status").textContent).toBe("Filtering…");
    await waitFor(() => expect(gate.reject).not.toBeNull());
    await act(async () => {gate.reject!(Error("Worker unavailable."));});
    await waitFor(() => expect(within(view.getByRole("group", {name: "Amounts"})).getByRole("alert").textContent).toContain("Worker unavailable."));
    expect(view.getByRole("group", {name: "Amounts"}).getAttribute("aria-busy")).toBe("false");
    expect(within(view.getByRole("group", {name: "Other amounts"})).queryByRole("alert")).toBeNull();
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
    view.unmount(); view = render(<Host />);
    expect(within(view.getByRole("group", {name: "Amounts"})).getByRole("alert").textContent).toContain("Worker unavailable.");
    gate.hold = false;
    fireEvent.click(within(view.getByRole("group", {name: "Amounts"})).getByRole("button", {name: "3"}));
    await waitFor(() => expect(within(view.getByRole("group", {name: "Amounts"})).getByRole("button", {name: "7"}).getAttribute("aria-pressed")).toBe("false"));
    expect(view.queryByRole("alert")).toBeNull(); expect(view.queryByRole("status")).toBeNull();
  } finally {session.dispose();}
});
