import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookPivotFieldHeaderReadModels, getWorkbookPivotFieldMenuReadModel} from "../workbook-pivot-field-menu";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 10, col: 9}};
async function fixture() {
  const session = createWorkbookSession({rows: 30, cols: 15}, error => {throw error;});
  await session.pasteText("Region\tSales\nEast\t20\nWest\t30\nNorth\t10");
  await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 5, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
  return session;
}
it("enumerates members only for an opened menu and applies a draft selection in one history step", async () => {
  const session = await fixture(), snapshot = session.snapshot(), members = vi.fn(snapshot.workbook.pivotMembers);
  const observed = {...snapshot, workbook: {...snapshot.workbook, pivotMembers: members}};
  expect(getWorkbookPivotFieldHeaderReadModels(observed, range)).toMatchObject([{enabled: true, filtered: false, sorted: false, fields: [{id: "region", label: "Region"}]}]);
  expect(members).not.toHaveBeenCalled();
  const menu = getWorkbookPivotFieldMenuReadModel(observed, "pivot-1", "region")!;
  expect(members).toHaveBeenCalledOnce();
  const east = menu.filter.members.findIndex(member => member.label === "East");
  const command = {...menu.filter.target!, edit: {kind: "members" as const, memberIndices: [east]}};
  expect((await session.execute(command)).status).toBe("committed");
  expect(session.snapshot().workbook.document().results.pivots["pivot-1"]!.result.rowTree.map(node => node.displayValue)).toEqual(["East"]);
  expect(getWorkbookPivotFieldHeaderReadModels(session.snapshot(), range)[0].filtered).toBe(true);
  expect(await session.execute(command)).toMatchObject({status: "rejected", code: "staleRevision"});
  const after = session.snapshot().workbook.document();
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(snapshot.workbook.document());
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  const next = getWorkbookPivotFieldMenuReadModel(session.snapshot(), "pivot-1", "region")!;
  expect((await session.execute({...next.filter.target!, edit: {kind: "members", memberIndices: next.filter.members.map((_, index) => index)}})).status).toBe("committed");
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.filters).toEqual([]);
  session.dispose();
});
it("rejects forged members and disables editing or protected menu owners", async () => {
  const session = await fixture(), menu = getWorkbookPivotFieldMenuReadModel(session.snapshot(), "pivot-1", "region")!, before = session.snapshot().workbook;
  for (const memberIndices of [[-1], [99], [0.5], [0, 0, 0, 0]]) {
    expect((await session.execute({...menu.filter.target!, edit: {kind: "members", memberIndices}})).status).toBe("rejected");
    expect(session.snapshot().workbook).toBe(before);
  }
  session.beginEdit("draft"); expect(getWorkbookPivotFieldMenuReadModel(session.snapshot(), "pivot-1", "region")).toBeNull();
  expect(getWorkbookPivotFieldHeaderReadModels(session.snapshot(), range)[0].enabled).toBe(false); session.cancelEdit();
  expect(getWorkbookPivotFieldMenuReadModel(session.snapshot(), "pivot-1", "missing")).toBeNull();
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, pivotTables: false}}});
  expect(getWorkbookPivotFieldHeaderReadModels(session.snapshot(), range)[0].enabled).toBe(false);
  expect(getWorkbookPivotFieldMenuReadModel(session.snapshot(), "pivot-1", "region")).toBeNull();
  session.dispose();
});
