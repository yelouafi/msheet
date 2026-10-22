import {afterEach, beforeEach, expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WORKBOOK_REFERENCE_PICK_SHORTCUTS, WorkbookInteractionController, getShortcutLabel, resolveReferencePickKey} from "../index";

let session: ReturnType<typeof createWorkbookSession>, controller: WorkbookInteractionController;
beforeEach(() => {
  session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  controller = new WorkbookInteractionController(session, error => {throw error;});
});
afterEach(() => {controller.dispose(); session.dispose();});
const begin = () => session.beginReferencePick({targetId: "chart-source", mode: "range", allowMultiple: true, sheetPolicy: "any", ownerSheetId: "sheet-1"});

it("binds Enter to commit and Escape to cancel an active pick", () => {
  expect(WORKBOOK_REFERENCE_PICK_SHORTCUTS.map(binding => [binding.commandId, binding.context, getShortcutLabel(WORKBOOK_REFERENCE_PICK_SHORTCUTS, binding.commandId, "other")]))
    .toEqual([["reference-pick-commit", "referencePick", "Enter"], ["reference-pick-cancel", "referencePick", "Escape"]]);
  expect(resolveReferencePickKey(session.snapshot(), {key: "Enter"})).toBeNull();
  expect(resolveReferencePickKey(session.snapshot(), {key: "Escape"})).toBeNull();
  expect(begin()).toBe(true);
  expect(resolveReferencePickKey(session.snapshot(), {key: "Enter"})).toEqual({kind: "commitReferencePick", targetId: "chart-source"});
  expect(resolveReferencePickKey(session.snapshot(), {key: "Escape"})).toEqual({kind: "cancelReferencePick", targetId: "chart-source"});
  expect(resolveReferencePickKey(session.snapshot(), {key: "Enter", shift: true})).toBeNull();
  expect(resolveReferencePickKey(session.snapshot(), {key: "Escape", composing: true})).toBeNull();
  expect(resolveReferencePickKey(session.snapshot(), {key: "ArrowDown"})).toBeNull();
});

it("ranks an active pick above the grid's Enter (begin edit) and Escape (clear clipboard)", async () => {
  expect(session.copySelection().status).toBe("copied");
  expect(begin()).toBe(true);
  expect(controller.handleGridKey({key: "Enter"})).toBeNull();
  expect(controller.handleGridKey({key: "Escape"})).toBeNull();
  expect(session.snapshot()).toMatchObject({editing: null, referencePick: {targetId: "chart-source"}});
  expect(session.snapshot().clipboard).not.toBeNull();
  // Other grid keys still move the live selection the pick projects.
  await controller.handleGridKey({key: "ArrowDown", shift: true});
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 1, col: 0}}]);
  expect(session.cancelReferencePick()).toBe(true);
  await controller.handleGridKey({key: "Escape"});
  expect(session.snapshot().clipboard).toBeNull();
  await controller.handleGridKey({key: "Enter"});
  expect(session.snapshot().editing?.status).toBe("editing");
});
