import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {WorkbookInteractionController} from "../workbook-interaction";

it("records whole intent for header drags and the corner while cell drags remain finite", async () => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  const controller = new WorkbookInteractionController(session, () => {});
  try {
    await controller.beginHeaderPointer(1, "sheet-1", {kind: "column", index: 2});
    await controller.moveHeaderPointer(1, "sheet-1", {kind: "column", index: 4});
    await controller.finishCellPointer(1);
    expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 2}, end: {row: 19, col: 4}, whole: "columns"}]);
    await controller.beginCellPointer(2, "sheet-1", {row: 0, col: 2});
    await controller.moveCellPointer(2, "sheet-1", {row: 19, col: 2});
    await controller.finishCellPointer(2);
    expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 2}, end: {row: 19, col: 2}}]);
    await controller.beginHeaderPointer(3, "sheet-1", {kind: "all"});
    await controller.finishCellPointer(3);
    expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 19, col: 25}, whole: "sheet"}]);
  } finally {controller.dispose(); session.dispose();}
});
