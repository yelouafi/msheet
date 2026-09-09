import {expect, it, vi} from "vitest";
import {createWorkbookSession, loadWorkbookSession, type WorkbookSession, type WorkbookSessionCommand} from "../../workbook-session";
import {getWorkbookPivotEditorReadModel} from "../../workbook-pivot-editor";
const sheetId = "sheet-1", pivotId = "pivot-1", sourceId = "pivot-source-1";
const region = "sales-source:field:1", sales = "sales-source:field:2";
const definition = () => ({rowFieldIds: [region], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: sales, caption: "Sum of Sales", summarizeBy: "sum" as const}]});
const create = () => ({kind: "pivot.create" as const, name: "PivotTable1", sheetId, anchor: {row: 5, col: 0},
  source: {kind: "range" as const, sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: [region, sales]}, definition: definition()});
async function commit(session: WorkbookSession, command: WorkbookSessionCommand) {
  const outcome = await session.execute(command); expect(outcome.status, JSON.stringify(outcome)).toBe("committed");
  if (outcome.status !== "committed") throw Error("Expected commit"); return outcome;
}
async function fixture() {
  const session = createWorkbookSession({rows: 30, cols: 10}, () => {});
  await commit(session, {kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  return session;
}
function total(session: WorkbookSession, id = pivotId) {
  const snapshot = session.snapshot().workbook, report = snapshot.pivotReports().find(report => report.id === id)!;
  return snapshot.cell(report.sheetId, report.range!.end)?.value;
}
async function history(session: WorkbookSession, before: ReturnType<WorkbookSession["snapshot"]>["workbook"], _outcome: Awaited<ReturnType<typeof commit>>) {
  const after = session.snapshot().workbook;
  expect((await session.undo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(before.document());
  expect((await session.redo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(after.document());
  const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(after.document())), {}, () => {}); expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error("Expected reload");
  try {expect(loaded.session.snapshot().workbook.document()).toEqual(after.document()); expect(loaded.session.snapshot().workbook.pivotReports()).toEqual(after.pivotReports());}
  finally {loaded.session.dispose();}
}
it("duplicates the original filtered report with retained source values and independent identity", async () => {
  const session = await fixture();
  try {
    await commit(session, {...create(), name: "Regional Sales", definition: {...definition(), filters: [{id: "regional-sales-filter", kind: "axisItems", fieldId: region, mode: "include", items: ["North"]}],
      style: {styleId: "mediumGreen", showRowHeaders: true, showColumnHeaders: true, bandedRows: true, bandedColumns: false}}});
    const original = session.snapshot().workbook.document().pivotTables[pivotId], beforeCollision = session.snapshot().workbook;
    const copy = {kind: "pivot.duplicate" as const, pivotId, name: "PivotTable1", sheetId, anchor: {row: 12, col: 0}};
    expect(await session.execute({...copy, anchor: {row: 6, col: 0}})).toMatchObject({status: "rejected", code: "pivotCollision"}); expect(session.snapshot().workbook).toBe(beforeCollision);
    await commit(session, {kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "15"}]});
    expect(session.snapshot().workbook.document().pivotSources[sourceId].revision).toBe(2);
    const before = session.snapshot().workbook, copied = await commit(session, copy), duplicate = session.snapshot().workbook.document().pivotTables["pivot-2"];
    expect(duplicate).toMatchObject({id: "pivot-2", name: "PivotTable1", sourceId, sheetId, anchor: {row: 12, col: 0}});
    expect(duplicate.definition.measures).toEqual(original.definition.measures); expect(duplicate.definition.style).toEqual(original.definition.style);
    expect(duplicate.definition.filters).toEqual([{id: "pivot-2:filter:1", kind: "axisItems", fieldId: region, mode: "include", items: ["North"]}]);
    expect(original.definition.filters[0].id).toBe("regional-sales-filter");
    expect(session.snapshot().workbook.pivotEditor("pivot-2")?.retained).toMatchObject({sourceRevision: 1, resultRevision: 1});
    expect(total(session, "pivot-2")).toEqual({kind: "number", value: 10}); expect(session.snapshot().workbook.document().pivotSources[sourceId].revision).toBe(2);
    await history(session, before, copied);
    const editBefore = session.snapshot().workbook, edited = await commit(session, {kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-2", definition: {...duplicate.definition, filters: []}}]});
    expect(total(session, "pivot-2")).toEqual({kind: "number", value: 30}); expect(total(session)).toEqual({kind: "number", value: 10});
    expect(session.snapshot().workbook.document().pivotTables[pivotId].definition.filters).toHaveLength(1); await history(session, editBefore, edited);
    const refreshBefore = session.snapshot().workbook, notify = vi.fn(), stop = session.subscribe(notify);
    const model = getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-2")!;
    const refreshed = await commit(session, model.refreshCommand!); stop(); expect(notify).toHaveBeenCalledOnce();
    expect(session.snapshot().workbook.pivotEditor("pivot-2")?.retained).toMatchObject({sourceRevision: 2, resultRevision: 3});
    expect(total(session)).toEqual({kind: "number", value: 15}); expect(total(session, "pivot-2")).toEqual({kind: "number", value: 35}); await history(session, refreshBefore, refreshed);
    await commit(session, {kind: "pivot.delete", pivotIds: [pivotId]});
    expect((await session.execute({kind: "pivot.deleteSources", sourceIds: [sourceId]})).status).toBe("rejected");
    await commit(session, {kind: "pivot.delete", pivotIds: ["pivot-2"]});
    await commit(session, {kind: "pivot.deleteSources", sourceIds: [sourceId]});
  } finally {session.dispose();}
});
it("checks protected siblings and refreshes only reports sharing the selected source identity", async () => {
  const session = await fixture();
  try {
    await commit(session, create());
    await commit(session, {kind: "sheet.create", name: "Linked"});
    await commit(session, {kind: "sheet.create", name: "Independent"});
    await commit(session, {...create(), name: "Linked", sheetId: "sheet-2", source: {kind: "existing", sourceId}});
    await commit(session, {...create(), name: "Independent", sheetId: "sheet-3"});
    await commit(session, {kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "15"}]});
    const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
    await commit(session, {kind: "sheet.protect", sheetId: "sheet-2", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, pivotTables: false}}});
    const blocked = session.snapshot(), model = getWorkbookPivotEditorReadModel(blocked, pivotId)!;
    expect(model.enabled).toBe(true); expect(model.refreshCommand).toBeNull(); expect(model.deleteCommand).not.toBeNull();
    const notify = vi.fn(), stop = session.subscribe(notify);
    expect(await session.execute({kind: "session.refreshPivot", pivotId, sheetId, expectedRevision: blocked.workbook.revision})).toMatchObject({status: "rejected", code: "unavailable"});
    stop(); expect(notify).not.toHaveBeenCalled(); expect(session.snapshot()).toBe(blocked);
    await commit(session, {kind: "sheet.unprotect", sheetId: "sheet-2"});
    const before = session.snapshot().workbook, refreshed = await commit(session, getWorkbookPivotEditorReadModel(session.snapshot(), pivotId)!.refreshCommand!);
    expect(total(session)).toEqual({kind: "number", value: 35}); expect(total(session, "pivot-2")).toEqual({kind: "number", value: 35});
    expect(total(session, "pivot-3")).toEqual({kind: "number", value: 30});
    expect(session.snapshot().workbook.pivotEditor("pivot-3")?.retained?.sourceChanged).toBe(true);
    await history(session, before, refreshed);
  } finally {session.dispose();}
});
