import {afterEach, beforeEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Editor routing must not load the legacy workbook");});
vi.mock("@msheet/session", () => {throw Error("Editor routing must use the current session entry");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "../index";

let session: ReturnType<typeof createWorkbookSession>, controller: WorkbookInteractionController;
const sheetId = "sheet-1", cell = {row: 0, col: 0};
beforeEach(() => {
  session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  controller = new WorkbookInteractionController(session, error => {throw error;});
});
afterEach(() => {controller.dispose(); session.dispose();});
function routing(target: "grid" | "editor") {
  expect(controller.getState()).toEqual({keyboardTarget: target, formulaReferencePointerId: null, cellSelectionPointerId: null});
}
async function handled(result: ReturnType<WorkbookInteractionController["handleGridKey"]>) {
  expect(result).not.toBeNull(); return await result;
}

it("routes grid arrows as navigation while staying in grid mode", async () => {
  await handled(controller.handleGridKey({key: "ArrowRight"}));
  expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 1}); routing("grid");
});
it("starts editing from grid text entry and switches routing to the editor", async () => {
  await handled(controller.handleGridKey({key: "x"}));
  expect(session.snapshot().editing).toMatchObject({cell, input: "x"}); routing("editor");
});
it("commits from the cell editor and moves selection", async () => {
  await controller.dispatch({kind: "beginEdit", input: "42"}); await handled(controller.handleEditorKey({key: "Enter"}, "cell"));
  expect(session.snapshot().editing).toBeNull();
  expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 0}); routing("grid");
  expect(session.snapshot().workbook.cell(sheetId, cell)?.value).toEqual({kind: "number", value: 42});
});
it("commits from the formula bar without moving selection", async () => {
  await controller.dispatch({kind: "beginEdit", input: "42"}); await handled(controller.handleEditorKey({key: "Enter"}, "formulaBar"));
  expect(session.snapshot().editing).toBeNull(); expect(session.snapshot().selection.activeCell).toEqual(cell); routing("grid");
  expect(session.snapshot().workbook.cell(sheetId, cell)?.value).toEqual({kind: "number", value: 42});
});
it("keeps rejected edits active across Enter, Tab, and pointer navigation", async () => {
  expect((await session.execute({kind: "dataValidation.create", sheetId, definition: {
    ranges: [{start: cell, end: cell}], allowBlank: true, invalidBehavior: "reject",
    condition: {kind: "list", source: {kind: "literal", values: ["Yes"]}}, errorMessage: {message: "Choose Yes."},
  }})).status).toBe("committed");
  const before = session.snapshot(); await controller.dispatch({kind: "beginEdit", input: "Maybe"});
  for (const key of ["Enter", "Tab"]) {
    session.setEditInput("Maybe");
    expect(await handled(controller.handleEditorKey({key}, "cell"))).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(session.snapshot().editing).toMatchObject({cell, input: "Maybe", status: "editing"});
    expect(session.snapshot().selection.activeCell).toEqual(cell); routing("editor");
    expect(session.snapshot().validationFeedback).toMatchObject({kind: "error", issue: {message: {message: "Choose Yes."}}});
  }
  expect(await controller.beginCellPointer(1, sheetId, {row: 1, col: 1})).toMatchObject({status: "rejected", code: "dataValidation"});
  expect(session.snapshot().selection.activeCell).toEqual(cell);
  expect(session.snapshot().editing).toMatchObject({cell, input: "Maybe"}); routing("editor");
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
});
it("inserts soft line breaks from editor surfaces without committing", async () => {
  const before = session.snapshot(); await controller.dispatch({kind: "beginEdit", input: "42"});
  await handled(controller.handleEditorKey({key: "Enter", alt: true}, "cell"));
  expect(session.snapshot().editing).toMatchObject({cell, input: "42\n", selectionStart: 3, selectionEnd: 3}); routing("editor");
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
});
it("inserts soft line breaks from the formula bar without moving selection", async () => {
  const before = session.snapshot(); await controller.dispatch({kind: "beginEdit", input: "42"});
  await handled(controller.handleEditorKey({key: "Enter", ctrl: true}, "formulaBar"));
  expect(session.snapshot().editing).toMatchObject({cell, input: "42\n", selectionStart: 3, selectionEnd: 3});
  expect(session.snapshot().selection.activeCell).toEqual(cell); routing("editor");
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
});
it("cancels editing from the editor surface and restores grid routing", async () => {
  const before = session.snapshot(); await controller.dispatch({kind: "beginEdit", input: "42"});
  await handled(controller.handleEditorKey({key: "Escape"}, "cell"));
  expect(session.snapshot().editing).toBeNull(); routing("grid");
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
});
