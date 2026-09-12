import {getWorkbookPivotFieldDragReadModel} from "../workbook-pivot-field-drag";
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
  expect(model.numberFormatSettings).toMatchObject({currencySymbol: "$", decimalSeparator: ".", thousandsSeparator: ","});
  expect(model.numberFormatSettings).not.toHaveProperty("displayLanguage");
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

it("captures field drag commands with insertion positions, no-op slots and exact history", async () => {
  const session = await fixture();
  const read = (source: Parameters<typeof getWorkbookPivotFieldDragReadModel>[2]) => getWorkbookPivotFieldDragReadModel(session.snapshot(), "pivot-1", source)!;
  const before = session.snapshot().workbook.document();
  const rowDrag = read({kind: "item", area: "rows", itemId: "month"});
  expect(rowDrag.areas.find(area => area.area === "rows")!.slots.map(slot => slot.command)).toEqual([null, null]);
  const move = rowDrag.areas.find(area => area.area === "columns")!.slots[0].command!;
  expect((await session.execute(move)).status).toBe("committed");
  expect(getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!.report.definition.columnFieldIds).toEqual(["month"]);
  expect(await session.execute(move)).toMatchObject({status: "rejected", code: "staleRevision"});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  const add = read({kind: "field", fieldId: "sales"}).areas.find(area => area.area === "rows")!.slots[0].command!;
  expect((await session.execute(add)).status).toBe("committed");
  const reorder = read({kind: "item", area: "rows", itemId: "sales"}).areas.find(area => area.area === "rows")!.slots;
  expect(reorder.slice(0, 2).map(slot => slot.command)).toEqual([null, null]);
  expect(reorder[2].command).toMatchObject({edit: {toIndex: 1}});
  expect((await session.execute(reorder[2].command!)).status).toBe("committed");
  expect(getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!.report.definition.rowFieldIds).toEqual(["month", "sales"]);
  expect(read({kind: "field", fieldId: "month"}).areas.find(area => area.area === "columns")!.slots[0].command).toBeNull();
  expect(read({kind: "item", area: "rows", itemId: "missing"})).toBeNull();
  session.beginEdit("x"); expect(read({kind: "field", fieldId: "month"})).toBeNull();
  session.dispose();
});

it("refreshes all independent sources atomically and respects every report's protection", async () => {
  const session = await fixture();
  session.goTo("A16"); await session.pasteText("Month\tSales\nFeb\t40");
  expect((await session.execute({kind: "pivot.create", name: "Second", sheetId: "sheet-1", anchor: {row: 20, col: 5},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 15, col: 0}, end: {row: 16, col: 1}}, fieldIds: ["month2", "sales2"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month2"], columnFieldIds: [], filters: [], measures: [{id: "sales2", sourceFieldId: "sales2", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "50"}, {row: 16, col: 1, input: "80"}]});
  const before = session.snapshot().workbook.document();
  const command = getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!.refreshAllCommand!;
  expect((await session.execute(command)).status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 6, col: 6})?.value).toEqual({kind: "number", value: 50});
  expect(session.snapshot().workbook.cell("sheet-1", {row: 21, col: 6})?.value).toEqual({kind: "number", value: 80});
  const after = session.snapshot().workbook.document(); await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  expect(await session.execute(command)).toMatchObject({status: "rejected", code: "staleRevision"});
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  await session.createSheet("Protected");
  expect((await session.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-2", sheetId: "sheet-2", anchor: {row: 0, col: 0}}]})).status).toBe("committed");
  await session.execute({kind: "sheet.protect", sheetId: "sheet-2", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, pivotTables: false}}});
  expect(getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!.refreshCommand).not.toBeNull();
  expect(getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!.refreshAllCommand).toBeNull();
  expect((await session.execute({...command, expectedRevision: session.snapshot().workbook.revision})).status).toBe("rejected");
  session.dispose();
});

it("cleans a source only after its last report is deleted and restores the complete transaction", async () => {
  const session = await fixture();
  await session.execute({kind: "pivot.duplicate", pivotId: "pivot-1", name: "Sibling", sheetId: "sheet-1", anchor: {row: 15, col: 5}});
  const {getWorkbookSlicerInsertionReadModel} = await import("../workbook-slicer-insertion");
  const slicer = getWorkbookSlicerInsertionReadModel(session.snapshot(), "pivot-2");
  if (!slicer.enabled) throw Error("Expected slicer insertion");
  expect((await session.execute({kind: "session.insertSlicer", expectedRevision: slicer.expectedRevision, definition: {...slicer.fields[0].definition, anchor: {cell: {row: 0, col: 9}, offsetX: 0, offsetY: 0, width: 230, height: 260}}})).status).toBe("committed");
  const before = session.snapshot().workbook.document(), sourceId = before.pivotTables['pivot-1'].sourceId;
  expect((await session.execute(getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!.deleteCommand!)).status).toBe("committed");
  expect(Object.keys(session.snapshot().workbook.document().pivotSources)).toEqual([sourceId]);
  const siblingOnly = session.snapshot().workbook.document();
  expect((await session.execute(getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-2")!.deleteCommand!)).status).toBe("committed");
  const deleted = session.snapshot().workbook.document();
  expect(Object.keys(deleted.pivotTables)).toHaveLength(0); expect(Object.keys(deleted.pivotSources)).toHaveLength(0);
  expect(Object.keys(deleted.sheetObjects)).toHaveLength(0);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(siblingOnly);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(deleted);
  await session.undo(); await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  session.dispose();
});
