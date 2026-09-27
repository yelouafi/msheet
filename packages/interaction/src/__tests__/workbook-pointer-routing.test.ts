import {afterEach, beforeEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Pointer routing must not load the legacy workbook");});
vi.mock("@msheet/session", () => {throw Error("Pointer routing must use the current session entry");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "../index";

let session: ReturnType<typeof createWorkbookSession>, controller: WorkbookInteractionController;
const sheetId = "sheet-1";
beforeEach(() => {
  session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  controller = new WorkbookInteractionController(session, error => {throw error;});
});
afterEach(() => {controller.dispose(); session.dispose();});
function down(row: number, col: number, extend = false, add = false) {return controller.beginCellPointer(1, sheetId, {row, col}, extend, add);}
function move(row: number, col: number) {return controller.moveCellPointer(1, sheetId, {row, col});}
function up() {controller.endCellPointer(1);}
function idle(target: "grid" | "editor") {
  expect(controller.getState()).toEqual({keyboardTarget: target, cellSelectionPointerId: null, formulaReferencePointerId: null});
}

it("selects a cell on pointer down and extends the selection while dragging", async () => {
  const before = session.snapshot(); await down(1, 1);
  expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 1});
  expect(controller.getState().cellSelectionPointerId).toBe(1);
  await move(3, 3); expect(session.snapshot().selection.ranges[0].end).toEqual({row: 3, col: 3});
  up(); idle("grid");
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
});
it("keeps selection drag mode active across intermediate pointer moves", async () => {
  await down(0, 0); await move(0, 0); expect(controller.getState().cellSelectionPointerId).toBe(1);
  await move(0, 1); await move(1, 1);
  expect(session.snapshot().selection.ranges[0].end).toEqual({row: 1, col: 1}); up(); idle("grid");
});
it("extends an existing selection on shift-click", async () => {
  await down(1, 1); up(); await down(3, 3, true);
  expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 1},
    ranges: [{start: {row: 1, col: 1}, end: {row: 3, col: 3}}]});
  up(); idle("grid");
});
it("adds a disjoint range on additive-click and drags only that range", async () => {
  await down(0, 0); up(); await down(2, 2, false, true); await move(3, 3); up();
  expect(session.snapshot().selection).toEqual({activeCell: {row: 2, col: 2}, ranges: [
    {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 2, col: 2}, end: {row: 3, col: 3}},
  ]}); idle("grid");
});
it("keeps keyboard input routed to the editor after formula ref clicks", async () => {
  await controller.dispatch({kind: "beginEdit", input: "="}); const before = session.snapshot(); await down(0, 0);
  expect(session.snapshot().editing?.input).toBe("=A1");
  expect(controller.getState()).toMatchObject({keyboardTarget: "editor", formulaReferencePointerId: 1});
  up(); idle("editor"); await controller.dispatch({kind: "insertEditText", text: "+"});
  expect(session.snapshot().editing).toMatchObject({input: "=A1+", selectionStart: 4, selectionEnd: 4});
  idle("editor"); expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
});
it("builds formula ranges through pointer drag without dropping editor routing", async () => {
  expect((await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 1, col: 1, input: "42"}, {row: 2, col: 1, input: "8"},
  ]})).status).toBe("committed");
  await controller.dispatch({kind: "beginEdit", input: "=SUM("}); const before = session.snapshot();
  await down(1, 1); await move(2, 1);
  expect(session.snapshot().editing?.input).toBe("=SUM(B2:B3");
  expect(controller.getState().formulaReferencePointerId).toBe(1); up(); idle("editor");
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
});
it("inserts the merge anchor when clicking a merged block during formula editing", async () => {
  expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "10"}]})).status).toBe("committed");
  expect((await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 1}},
    mode: "all", coveredContent: "reject"})).status).toBe("committed");
  session.goTo("C1"); await controller.dispatch({kind: "beginEdit", input: "="});
  await down(0, 1); up(); expect(session.snapshot().editing?.input).toBe("=A1"); idle("editor");
});
