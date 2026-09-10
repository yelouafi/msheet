import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookSnapshot} from "../index";
const sheetId = "sheet-1", pivotId = "pivot-1";
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 30, cols: 12}, () => {});
  const commit = async (command: WorkbookCommand) => expect((await runtime.execute(command)).status).toBe("committed");
  await commit({kind: "cells.write", sheetId, writes: [["Region", "Product", "Sales"], ["East", "Apples", "10"], ["East", "Pears", "20"], ["West", "Apples", "5"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  const source = {kind: "range" as const, sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}},
    fieldIds: ["region", "product", "sales"], refreshPolicy: "manual" as const};
  const definition = (id: string) => ({rowFieldIds: ["product"], columnFieldIds: [], filters: [],
    measures: [{id, sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum" as const}]});
  await commit({kind: "pivot.create", name: "Sales", sheetId, anchor: {row: 8, col: 0}, source, definition: definition("sales-sum")});
  const sourceId = runtime.snapshot().pivotReports()[0].sourceId;
  const connected = async () => {
    await commit({kind: "pivot.create", name: "Connected", sheetId, anchor: {row: 16, col: 0},
      source: {kind: "existing", sourceId}, definition: definition("sales-sum-16")});
    return runtime.snapshot().pivotReports().find(report => report.name === "Connected")!.id;
  };
  const slicer = async (host = sheetId, row = 8, col = 4) => {
    const previous = new Set(runtime.snapshot().objects(host).map(object => object.id));
    await commit({kind: "slicer.create", definition: {sheetId: host, name: "Region", zIndex: 0,
      anchor: {cell: {row, col}, offsetX: 0, offsetY: 0, width: 220, height: 280}, slicer: {sourceId, fieldId: "region", pivotTableIds: [pivotId]}}});
    return runtime.snapshot().objects(host).find(object => !previous.has(object.id))!.id;
  };
  const select = (objectId: string, value: string | null) => commit({kind: "slicer.setSelection", objectId, values: value === null ? null : [value]});
  const connect = (objectId: string, pivotIds: string[]) => commit({kind: "slicer.setConnections", objectId, pivotIds});
  return {runtime, commit, source, sourceId, definition, connected, slicer, select, connect};
}
function total(snapshot: WorkbookSnapshot, id = pivotId) {
  const value = snapshot.document().results.pivots[id].result.cells.find(cell => cell.role === "grandTotal")?.value;
  return value && typeof value === "object" && value.kind === "number" ? value.value : null;
}
const filters = (snapshot: WorkbookSnapshot, id = pivotId) => snapshot.pivotEditor(id)!.report.definition.filters;
it("duplicates the original sheet-owned report, source and selected slicer connections", async () => {
  const f = await fixture(), objectId = await f.slicer();
  await f.select(objectId, "East");
  await f.commit({kind: "sheet.duplicate", sheetId, beforeSheetId: null});
  const snapshot = f.runtime.snapshot(), copiedSheet = snapshot.sheets.find(sheet => sheet.id !== sheetId)!;
  const report = snapshot.pivotReports().find(report => report.sheetId === copiedSheet.id)!;
  const object = snapshot.objects(copiedSheet.id).find(object => object.kind === "slicer")!;
  expect(report.id).not.toBe(pivotId); expect(report.sourceId).not.toBe(f.sourceId);
  expect(snapshot.document().pivotSources[report.sourceId]).toMatchObject({kind: "range", sheetId: copiedSheet.id});
  expect(object.id).not.toBe(objectId);
  expect(object).toMatchObject({kind: "slicer", slicer: {sourceId: report.sourceId, pivotTableIds: [report.id], selectedMemberKeys: ["string:4:East"]}});
  expect(filters(snapshot, report.id)).toEqual([expect.objectContaining({kind: "slicerItems", slicerId: object.id})]);
  expect(total(snapshot, report.id)).toBe(30); expect(total(snapshot)).toBe(30);
});
it("preserves off-axis selection through report edits and clears it explicitly", async () => {
  const f = await fixture(), objectId = await f.slicer();
  expect(f.runtime.snapshot().object(objectId)).toMatchObject({kind: "slicer", name: "Region", slicer: {sourceId: f.sourceId, fieldId: "region", pivotTableIds: [pivotId]}});
  await f.select(objectId, "East");
  expect(f.runtime.snapshot().object(objectId)).toMatchObject({slicer: {selectedMemberKeys: ["string:4:East"]}});
  expect(filters(f.runtime.snapshot())).toEqual([{id: `pivot-slicer-filter:${objectId}`, kind: "slicerItems", slicerId: objectId, fieldId: "region", mode: "include", items: ["East"]}]);
  expect(total(f.runtime.snapshot())).toBe(30);
  const result = await f.runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId,
    definition: {...f.runtime.snapshot().pivotEditor(pivotId)!.report.definition, filters: [], reportLayout: "tabular"}}]});
  expect(["committed", "unchanged"]).toContain(result.status);
  expect(filters(f.runtime.snapshot())).toEqual([expect.objectContaining({kind: "slicerItems", slicerId: objectId})]);
  expect(total(f.runtime.snapshot())).toBe(30);
  await f.select(objectId, null);
  expect(f.runtime.snapshot().object(objectId)).toMatchObject({kind: "slicer", slicer: {pivotTableIds: [pivotId]}});
  expect(filters(f.runtime.snapshot())).toEqual([]); expect(total(f.runtime.snapshot())).toBe(35);
});
it("clears both reports on slicer deletion and cascades a single-report slicer on report deletion", async () => {
  const f = await fixture(), second = await f.connected(), first = await f.slicer();
  await f.connect(first, [pivotId, second]); await f.select(first, "West");
  expect(total(f.runtime.snapshot())).toBe(5); expect(total(f.runtime.snapshot(), second)).toBe(5);
  await f.commit({kind: "slicer.delete", objectIds: [first]});
  expect(filters(f.runtime.snapshot())).toEqual([]); expect(filters(f.runtime.snapshot(), second)).toEqual([]);
  expect(total(f.runtime.snapshot())).toBe(35); expect(total(f.runtime.snapshot(), second)).toBe(35);
  const another = await f.slicer();
  await f.commit({kind: "pivot.delete", pivotIds: [pivotId]});
  expect(f.runtime.snapshot().object(another)).toBeUndefined();
});
it("restores durable identity, connections, selection and filtering from a committed host save", async () => {
  const f = await fixture(), second = await f.connected(), objectId = await f.slicer();
  let saved: unknown;
  const unsubscribe = f.runtime.subscribe(commit => {saved = JSON.parse(JSON.stringify(commit.after.document()));});
  await f.connect(objectId, [pivotId, second]); await f.select(objectId, "West");
  const loaded = loadWorkbookRuntime(saved, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") return;
  const restored = loaded.runtime.snapshot();
  expect(restored.object(objectId)).toMatchObject({id: objectId, kind: "slicer", slicer: {sourceId: f.sourceId, fieldId: "region", pivotTableIds: [pivotId, second], selectedMemberKeys: ["string:4:West"]}});
  for (const id of [pivotId, second]) {
    expect(filters(restored, id)).toEqual([expect.objectContaining({kind: "slicerItems", slicerId: objectId, items: ["West"]})]);
    expect(total(restored, id)).toBe(5);
  }
  unsubscribe();
});
it("clears the connected report when the slicer host sheet is deleted", async () => {
  const f = await fixture(); await f.commit({kind: "sheet.create", name: "Slicers"});
  const objectId = await f.slicer("sheet-2", 0, 0); await f.select(objectId, "West");
  expect(total(f.runtime.snapshot())).toBe(5);
  await f.commit({kind: "sheet.delete", sheetId: "sheet-2"});
  expect(f.runtime.snapshot().object(objectId)).toBeUndefined();
  expect(filters(f.runtime.snapshot())).toEqual([]); expect(total(f.runtime.snapshot())).toBe(35);
});
it("connects and disconnects same-source reports while preserving the one West selection", async () => {
  const f = await fixture(), second = await f.connected(), objectId = await f.slicer(sheetId, 8, 5);
  await f.select(objectId, "West"); expect(total(f.runtime.snapshot())).toBe(5); expect(total(f.runtime.snapshot(), second)).toBe(35);
  await f.connect(objectId, [pivotId, second]);
  expect(f.runtime.snapshot().object(objectId)).toMatchObject({slicer: {pivotTableIds: [pivotId, second]}});
  expect(total(f.runtime.snapshot())).toBe(5); expect(total(f.runtime.snapshot(), second)).toBe(5);
  expect(filters(f.runtime.snapshot(), second)).toEqual([expect.objectContaining({kind: "slicerItems", slicerId: objectId, items: ["West"]})]);
  await f.connect(objectId, [second]);
  expect(f.runtime.snapshot().object(objectId)).toMatchObject({slicer: {pivotTableIds: [second]}});
  expect(total(f.runtime.snapshot())).toBe(35); expect(total(f.runtime.snapshot(), second)).toBe(5);
  expect(filters(f.runtime.snapshot())).toEqual([]);
});
it("rejects a connection to a distinct source over the same range without changing the slicer", async () => {
  const f = await fixture();
  await f.commit({kind: "pivot.create", name: "Other", sheetId, anchor: {row: 22, col: 0}, source: f.source, definition: f.definition("other-sales-sum")});
  const other = f.runtime.snapshot().pivotReports().find(report => report.name === "Other")!;
  expect(other.sourceId).not.toBe(f.sourceId);
  const objectId = await f.slicer(sheetId, 8, 5), before = f.runtime.snapshot();
  expect(await f.runtime.execute({kind: "slicer.setConnections", objectId, pivotIds: [pivotId, other.id]})).toMatchObject({status: "rejected"});
  expect(f.runtime.snapshot()).toBe(before);
  expect(before.object(objectId)).toMatchObject({slicer: {pivotTableIds: [pivotId]}});
});
it("rolls back both reports and selection when clearing the filter collides with the second report's blocker", async () => {
  const f = await fixture(), second = await f.connected(), objectId = await f.slicer(sheetId, 8, 5);
  await f.connect(objectId, [pivotId, second]); await f.select(objectId, "West");
  const initial = f.runtime.snapshot(), firstRevision = initial.pivotEditor(pivotId)!.retained!.resultRevision;
  const secondRevision = initial.pivotEditor(second)!.retained!.resultRevision;
  const region = initial.pivotEditor(second)!.retained!.range!, row = region.end.row + 1, col = region.start.col;
  await f.commit({kind: "cells.write", sheetId, writes: [{row, col, input: "Blocked"}]});
  const before = f.runtime.snapshot(); let publications = 0;
  const unsubscribe = f.runtime.subscribe(() => publications++);
  expect(await f.runtime.execute({kind: "slicer.setSelection", objectId, values: null})).toMatchObject({status: "rejected", code: "pivotCollision"});
  expect(f.runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  expect(before.object(objectId)).toMatchObject({slicer: {selectedMemberKeys: ["string:4:West"]}});
  expect(before.pivotEditor(pivotId)!.retained!.resultRevision).toBe(firstRevision);
  expect(before.pivotEditor(second)!.retained!.resultRevision).toBe(secondRevision);
  expect(total(before)).toBe(5); expect(total(before, second)).toBe(5);
  await f.commit({kind: "cells.write", sheetId, writes: [{row, col, input: ""}]});
  await f.select(objectId, null);
  expect(total(f.runtime.snapshot())).toBe(35); expect(total(f.runtime.snapshot(), second)).toBe(35); unsubscribe();
});
