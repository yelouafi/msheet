// @vitest-environment jsdom
import {cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {useSyncExternalStore} from "react";
import {createWorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "@msheet/renderer";
import {WorkbookSlicerOverlay} from "../WorkbookSlicerOverlay";
afterEach(() => {cleanup(); vi.unstubAllGlobals();});
async function fixture() {
  const runtime = createWorkbookSession({rows: 20, cols: 15}, () => {});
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
