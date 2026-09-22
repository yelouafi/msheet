import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {createWorkbookPivotInsertion} from "../workbook-pivot-insertion";
import {getWorkbookActivePivotReport} from "../workbook-pivot-editor";
async function fixture() {
  const session = createWorkbookSession({rows: 30, cols: 15}, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
  return session;
}
it("creates and selects an automatic report with exact workbook and selection undo/redo", async () => {
  const session = await fixture(), before = session.snapshot(), insertion = createWorkbookPivotInsertion(session), model = insertion.read();
  expect(model).toMatchObject({enabled: true, rowCount: 2, source: {kind: "range"}, fields: [{name: "Month"}, {name: "Sales"}]});
  if (!model.enabled) throw new Error("Expected source");
  expect((await insertion.submit({name: model.name, initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).status).toBe("committed");
  const after = session.snapshot();
  expect(after.activeSheetId).toBe("sheet-2"); expect(getWorkbookActivePivotReport(after)?.id).toBe("pivot-1");
  expect(after.workbook.pivotEditor("pivot-1")!.report.definition).toMatchObject({rowFieldIds: ["field-1"], measures: [{sourceFieldId: "field-2", summarizeBy: "sum"}]});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().activeSheetId).toBe("sheet-1"); expect(session.snapshot().selection).toEqual(before.selection);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  expect(session.snapshot().activeSheetId).toBe("sheet-2"); insertion.dispose(); session.dispose();
});
it("keeps an initially empty report selectable at its authored anchor", async () => {
  const session = await fixture(), insertion = createWorkbookPivotInsertion(session);
  expect((await insertion.submit({name: "Empty", initialFieldPlacement: "empty", destination: {kind: "existingSheet", sheetId: "sheet-1", anchor: "F8"}})).status).toBe("committed");
  expect(session.snapshot().selection.activeCell).toEqual({row: 7, col: 5});
  expect(getWorkbookActivePivotReport(session.snapshot())?.id).toBe("pivot-1");
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.measures).toEqual([]);
  insertion.dispose(); session.dispose();
});
it("captures the original source and rejects stale, disposed and invalid destination submissions", async () => {
  const session = await fixture(), insertion = createWorkbookPivotInsertion(session), before = session.snapshot().workbook;
  const history = session.snapshot().history;
  for (const [sheetId, anchor] of [["sheet-1", ""], ["sheet-1", "F8:G9"], ["missing", "F8"]]) {
    expect(await insertion.submit({name: "Bad", initialFieldPlacement: "automatic", destination: {kind: "existingSheet", sheetId: sheetId!, anchor: anchor!}}))
      .toMatchObject({status: "rejected", code: "invalidPivotDestination"});
    expect(session.snapshot().history).toEqual(history);
  }
  expect(session.snapshot().workbook).toBe(before);
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "99"}]});
  expect(await insertion.submit({name: "Stale", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: "Report"}})).toMatchObject({status: "rejected", code: "staleRevision"});
  insertion.dispose(); expect((await insertion.submit({name: "Closed", initialFieldPlacement: "empty", destination: {kind: "newSheet", name: "Closed"}})).status).toBe("rejected");
  expect(session.snapshot().workbook.sheets).toHaveLength(1); session.dispose();
});
it("uses the active table source and does not steal navigation while creation is queued", async () => {
  const session = await fixture();
  await session.execute({kind: "table.create", sheetId: "sheet-1", name: "SalesData", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  const insertion = createWorkbookPivotInsertion(session);
  expect(insertion.read()).toMatchObject({enabled: true, source: {kind: "table", tableId: "table-1"}});
  const pending = insertion.submit({name: "Report", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: "Report"}});
  session.select("sheet-1", {activeCell: {row: 12, col: 0}, ranges: [{start: {row: 12, col: 0}, end: {row: 12, col: 0}}]});
  expect((await pending).status).toBe("committed");
  expect(session.snapshot().activeSheetId).toBe("sheet-1"); expect(session.snapshot().selection.activeCell.row).toBe(12);
  insertion.dispose(); session.dispose();
});
