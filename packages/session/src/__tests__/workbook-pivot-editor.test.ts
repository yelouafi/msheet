import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookPivotEditorReadModel} from "../workbook-pivot-editor";
async function fixture() {
  const session = createWorkbookSession({rows: 30, cols: 15}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Month\tSales\nJan\t10");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 5, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["month", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  return session;
}
it("finds the active report and retains an explicit owner across navigation", async () => {
  const session = await fixture();
  expect(getWorkbookPivotEditorReadModel(session.snapshot())).toBeNull();
  session.select("sheet-1", {activeCell: {row: 5, col: 5}, ranges: [{start: {row: 5, col: 5}, end: {row: 5, col: 5}}]});
  const before = session.snapshot(), model = getWorkbookPivotEditorReadModel(before)!;
  expect(model).toMatchObject({pivotId: "pivot-1", enabled: true, report: {name: "Report"}});
  expect(getWorkbookPivotEditorReadModel(before)).toBe(model);
  await session.createSheet("Other");
  expect(getWorkbookPivotEditorReadModel(session.snapshot())).toBeNull();
  expect(getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")?.sheetId).toBe("sheet-1");
  expect(getWorkbookPivotEditorReadModel(before)).toBe(model);
  session.beginEdit("1");
  expect(getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")).toMatchObject({enabled: false, refreshCommand: null, deleteCommand: null});
  expect((await session.execute({...model.refreshCommand!, expectedRevision: session.snapshot().workbook.revision})).status).toBe("rejected");
  session.dispose();
});
it("refreshes retained results with stale rejection and exact history", async () => {
  const session = await fixture(), model = getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!;
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "99"}]});
  expect(await session.execute(model.refreshCommand!)).toMatchObject({status: "rejected", code: "staleRevision"});
  const stale = getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!, before = session.snapshot().workbook.document();
  expect(stale.retained?.sourceChanged).toBe(true);
  expect((await session.execute(stale.refreshCommand!)).status).toBe("committed");
  expect(getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!.retained?.sourceChanged).toBe(false);
  expect((await session.undo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(before);
  expect(getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!.retained?.sourceChanged).toBe(true);
  session.dispose();
});
it("renames and deletes only the captured visible report owner", async () => {
  const session = await fixture(), model = getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!;
  const rename = {kind: "session.renamePivot" as const, pivotId: model.pivotId, sheetId: model.sheetId, expectedRevision: model.expectedRevision, name: "Revenue"};
  expect((await session.execute({...rename, sheetId: "missing"})).status).toBe("rejected");
  expect((await session.execute(rename)).status).toBe("committed");
  const renamed = getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!;
  expect(renamed.report.name).toBe("Revenue");
  expect(model.report.name).toBe("Report");
  expect((await session.execute(renamed.deleteCommand!)).status).toBe("committed");
  expect(getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")).toBeNull();
  expect((await session.undo())?.status).toBe("committed");
  expect(getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!.report.name).toBe("Revenue");
  session.dispose();
});
it("disables protected reports and rejects forged management commands", async () => {
  const session = await fixture();
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  expect((await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {
    permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, pivotTables: false}}})).status).toBe("committed");
  const snapshot = session.snapshot(), model = getWorkbookPivotEditorReadModel(snapshot, "pivot-1")!;
  expect(model).toMatchObject({enabled: false, refreshCommand: null, deleteCommand: null});
  for (const kind of ["session.refreshPivot", "session.deletePivot"] as const) {
    expect((await session.execute({kind, pivotId: model.pivotId, sheetId: model.sheetId, expectedRevision: model.expectedRevision})).status).toBe("rejected");
    expect(session.snapshot().workbook).toBe(snapshot.workbook);
  }
  session.dispose();
});
