import {afterEach, beforeEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Command routing must not load the legacy workbook");});
vi.mock("@msheet/session", () => {throw Error("Command routing must use the current session entry");});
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

it("routes Ctrl+D and Ctrl+R to source-edge fill commands", async () => {
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Down"}, {row: 4, col: 0, input: "Right"},
  ]});
  const depth = session.snapshot().history.undoDepth;
  session.goTo("A1:A3"); await handled(controller.handleGridKey({key: "d", ctrl: true}));
  expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 0})?.input).toBe("Down");
  session.goTo("A5:C5"); await handled(controller.handleGridKey({key: "r", ctrl: true}));
  expect(session.snapshot().workbook.cell(sheetId, {row: 4, col: 2})?.input).toBe("Right");
  expect(session.snapshot().history.undoDepth).toBe(depth + 2);
  session.goTo("A9"); const before = session.snapshot();
  await handled(controller.handleGridKey({key: "d", ctrl: true}));
  await handled(controller.handleGridKey({key: "r", ctrl: true}));
  expect(session.snapshot().history).toEqual(before.history);
  expect(session.snapshot().workbook).toBe(before.workbook);
});
it("preserves clipboard overlays for navigation keys and dismisses them for edits", async () => {
  expect(session.copySelection().status).toBe("copied");
  const clipboard = session.snapshot().clipboard; expect(clipboard).not.toBeNull(); expect(session.snapshot().clipboardOverlayVisible).toBe(true);
  await handled(controller.handleGridKey({key: "ArrowRight"}));
  expect(session.snapshot().clipboard).toBe(clipboard); expect(session.snapshot().clipboardOverlayVisible).toBe(true);
  await handled(controller.handleGridKey({key: "x"}));
  expect(session.snapshot().clipboardOverlayVisible).toBe(false); expect(session.snapshot().clipboard).toBe(clipboard); routing("editor");
});
it("consumes Delete when validation rejects clearing the selection", async () => {
  await session.execute({kind: "dataValidation.create", sheetId, definition: {
    ranges: [{start: cell, end: cell}], allowBlank: false, invalidBehavior: "reject",
    condition: {kind: "list", source: {kind: "literal", values: ["North"]}},
  }});
  await session.pasteText("North"); expect(session.copySelection().status).toBe("copied");
  const before = session.snapshot();
  expect(await handled(controller.handleGridKey({key: "Delete"}))).toMatchObject({status: "rejected", code: "dataValidation"});
  expect(session.snapshot().workbook.cell(sheetId, cell)?.input).toBe("North");
  expect(session.snapshot().clipboardOverlayVisible).toBe(before.clipboardOverlayVisible); expect(session.snapshot().clipboard).toBe(before.clipboard);
  expect(session.snapshot().validationFeedback).toMatchObject({kind: "error", issue: {...cell}});
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
});

it.each([['b', 'bold'], ['i', 'italic'], ['u', 'underline']] as const)("toggles %s formatting through grid shortcuts with history", async (key, style) => {
  const before = session.snapshot();
  expect((await handled(controller.handleGridKey({key, ctrl: true})))?.status).toBe("committed");
  expect(session.snapshot().workbook.cell(sheetId, cell)?.format?.[style]).toBe(true);
  expect((await handled(controller.handleGridKey({key: key.toUpperCase(), meta: true})))?.status).toBe("committed");
  expect(session.snapshot().workbook.cell(sheetId, cell)?.format?.[style]).toBe(false);
  await session.undo(); expect(session.snapshot().workbook.cell(sheetId, cell)?.format?.[style]).toBe(true);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  for (const modifiers of [{ctrl: true, shift: true}, {meta: true, alt: true}])
    expect(controller.handleGridKey({key, ...modifiers})).toBeNull();
  await controller.dispatch({kind: "keyboardTarget", target: "editor"});
  expect(controller.handleGridKey({key, ctrl: true})).toBeNull();
  await controller.dispatch({kind: "beginEdit", input: "draft"});
  expect(controller.handleGridKey({key, meta: true})).toBeNull();
});
