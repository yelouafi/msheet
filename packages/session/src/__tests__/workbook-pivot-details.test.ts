import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookPivotDetailsReadModel} from "../workbook-pivot-details";
import {getWorkbookContextMenuReadModel} from "../workbook-context-menu";
async function fixture() {
  const session = createWorkbookSession({rows: 30, cols: 15}, () => {});
  await session.pasteText("Region\tSales\nNorth\t10\nSouth\t20");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 5, col: 5},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}},
      fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [],
      measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const document = session.snapshot().workbook.document(), pivot = document.pivotTables["pivot-1"];
  const total = document.results.pivots["pivot-1"].layout.cells.find(cell => cell.role === "grandTotal")!;
  const cell = {row: pivot.anchor.row + total.offset.row, col: pivot.anchor.col + total.offset.col};
  session.select("sheet-1", {activeCell: cell, ranges: [{start: cell, end: cell}]});
  return session;
}
it("offers Show Details for a published value and restores workbook and selection in one undo", async () => {
  const session = await fixture(), before = session.snapshot(), model = getWorkbookPivotDetailsReadModel(before);
  expect(model.enabled).toBe(true);
  expect(getWorkbookContextMenuReadModel(before, "cell").sections.find(section => section.id === "pivot")?.items)
    .toEqual([{id: "pivot.showDetails", enabled: true, command: model.command}]);
  if (!model.command) throw new Error("Expected Show Details command");
  expect((await session.execute(model.command)).status).toBe("committed");
  const after = session.snapshot();
  expect(after.activeSheetId).toBe("sheet-2"); expect(after.selection.activeCell).toEqual({row: 0, col: 0});
  expect(after.workbook.sheets[1].name).toBe("Details 1");
  expect(after.workbook.format("sheet-2", {row: 0, col: 0}).format?.bold).toBe(true);
  expect(after.workbook.cell("sheet-2", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 10});
  expect(getWorkbookPivotDetailsReadModel(after)).toMatchObject({enabled: false, command: null});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().activeSheetId).toBe(before.activeSheetId); expect(session.snapshot().selection).toEqual(before.selection);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  expect(session.snapshot().selection).toEqual(after.selection); expect(session.snapshot().activeSheetId).toBe(after.activeSheetId);
  session.dispose();
});
it("rejects a stale menu command without creating a worksheet", async () => {
  const session = await fixture(), command = getWorkbookPivotDetailsReadModel(session.snapshot()).command!;
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "99"}]});
  const before = session.snapshot();
  expect(await session.execute(command)).toMatchObject({status: "rejected", code: "staleRevision"});
  expect(session.snapshot().workbook).toBe(before.workbook);
  const current = getWorkbookPivotDetailsReadModel(session.snapshot()).command!;
  expect((await session.execute(current)).status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-2", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 10});
  session.dispose();
});
it("does not steal navigation while extraction is queued", async () => {
  const session = await fixture(), command = getWorkbookPivotDetailsReadModel(session.snapshot()).command!;
  const pending = session.execute(command), cell = {row: 12, col: 0};
  session.select("sheet-1", {activeCell: cell, ranges: [{start: cell, end: cell}]});
  expect((await pending).status).toBe("committed");
  expect(session.snapshot().activeSheetId).toBe("sheet-1"); expect(session.snapshot().selection.activeCell).toEqual(cell);
  session.dispose();
});
it("clears the old clipboard after extraction without clearing a newer copy", async () => {
  const session = await fixture();
  expect(session.copySelection().status).toBe("copied");
  const command = getWorkbookPivotDetailsReadModel(session.snapshot()).command!;
  expect((await session.execute(command)).status).toBe("committed");
  expect(session.snapshot().clipboard).toBeNull();
  await session.undo();
  const next = getWorkbookPivotDetailsReadModel(session.snapshot()).command!;
  const pending = session.execute(next);
  expect(session.copySelection().status).toBe("copied");
  const clipboard = session.snapshot().clipboard;
  expect((await pending).status).toBe("committed");
  expect(session.snapshot().clipboard).toBe(clipboard);
  session.dispose();
});
