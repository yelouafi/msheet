import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import { createWorkbookRuntime, loadWorkbookRuntime, type SlicerCreationDefinition } from "../index";
const pivot = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
const source = {kind: "range" as const, sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual" as const};
const definition = (): SlicerCreationDefinition => ({sheetId: "sheet-1", name: "Amounts", zIndex: 0,
  anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100},
  slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: ["pivot-1", "pivot-2"], presentation: "timeline", timelineLevel: "month"}});
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 20, cols: 15}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "2024-01-03"}, {row: 2, col: 0, input: "2024-02-07"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0}, source, definition: pivot})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.create", name: "Other", sheetId: "sheet-2", anchor: {row: 8, col: 0}, source: {kind: "existing", sourceId: "pivot-source-1"}, definition: pivot})).status).toBe("committed");
  return runtime;
}

it("owns new timeline connections, preserves reports, and supports history, reload and deletion", async () => {
  const runtime = await fixture(), before = runtime.snapshot().document(), input = definition();
  const pending = runtime.execute({kind: "slicer.create", definition: input});
  input.name = "Mutated"; input.slicer.pivotTableIds = [];
  const created = await pending; expect(created.status).toBe("committed");
  const after = runtime.snapshot().document();
  expect(after.sheetObjects["object-1"]).toEqual({...definition(), kind: "slicer", id: "object-1"});
  expect(after.results.pivots).toEqual(before.results.pivots);
  expect(after.pivotTables).toEqual(before.pivotTables);
  const loaded = loadWorkbookRuntime(after, {}, () => {}); expect(loaded.status).toBe("loaded");
  if (created.status !== "committed" || loaded.status !== "loaded") throw new Error("Expected commit and load");
  await runtime.restore(created.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(created.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  expect((await loaded.runtime.execute({kind: "slicer.create", definition: {...definition(), slicer: {...definition().slicer, presentation: "list", timelineLevel: undefined}}})).status).toBe("committed");
  expect(loaded.runtime.snapshot().document().sheetObjects["object-2"]).toBeDefined();
  expect((await runtime.execute({kind: "slicer.delete", objectIds: ["object-1"]})).status).toBe("committed");
  expect(runtime.snapshot().document().results.pivots).toEqual(before.results.pivots);
});

it("rejects invalid connections and payloads, preserves identity on failure and honors protection", async () => {
  const runtime = await fixture(), before = runtime.snapshot();
  for (const slicer of [
    {...definition().slicer, sourceId: "missing"}, {...definition().slicer, fieldId: "missing"},
    {...definition().slicer, pivotTableIds: ["missing"]}, {...definition().slicer, pivotTableIds: ["pivot-1", "pivot-1"]},
    {...definition().slicer, selectedMemberKeys: []},
  ]) {
    expect(await runtime.execute({kind: "slicer.create", definition: {...definition(), slicer}})).toMatchObject({status: "rejected", code: "invalidSlicer"});
    expect(runtime.snapshot()).toBe(before);
  }
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "slicer.create", definition: definition()}, {kind: "chart.delete", objectIds: ["missing"]},
  ]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
  await runtime.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects: false}}});
  expect(await runtime.execute({kind: "slicer.create", definition: definition()})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  await runtime.execute({kind: "sheet.unprotect", sheetId: "sheet-1"});
  expect((await runtime.execute({kind: "slicer.create", definition: definition()})).status).toBe("committed");
  expect(runtime.snapshot().document().sheetObjects["object-1"]).toBeDefined();
});

it("reads the retained date display format without substituting current source formatting", async () => {
  const runtime = await fixture();
  expect((await runtime.execute({kind: "slicer.create", definition: definition()})).status).toBe("committed");
  const initial = runtime.snapshot(), captured = initial.document().results.pivots["pivot-1"].sourceSnapshot.fields.find(field => field.id === "amount")!;
  expect(initial.slicerMembers("object-1")?.displayFormat).toBe(captured.displayFormat);
  expect(captured.displayFormat).toBe("m/d/yy");
  expect(initial.slicerMembers("object-1")?.displayFormat).toBe("m/d/yy");
  await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [
    {row: 1, col: 0, format: {displayFormat: "yyyy-mm-dd"}}, {row: 2, col: 0, format: {displayFormat: "yyyy-mm-dd"}},
  ]});
  expect(runtime.snapshot().slicerMembers("object-1")?.displayFormat).toBe(captured.displayFormat);
  expect((await runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]})).status).toBe("committed");
  expect(runtime.snapshot().slicerMembers("object-1")?.displayFormat).toBe("yyyy-mm-dd");
  expect(initial.slicerMembers("object-1")?.displayFormat).toBe(captured.displayFormat);
});
