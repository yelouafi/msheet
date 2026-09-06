import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults } from "@msheet/core/protection";
import { createWorkbookRuntime, loadWorkbookRuntime } from "../index";
async function fixture(protectedOwner?: "object" | "pivot", shared = false) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 15}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: shared ? ["amount"] : [], columnFieldIds: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}],
      filters: []},
  })).status).toBe("committed");
  if (shared) {
    await runtime.execute({kind: "sheet.create", name: "Other report"});
    expect((await runtime.execute({kind: "pivot.create", name: "Other report", sheetId: "sheet-3", anchor: {row: 0, col: 0},
      source: {kind: "existing", sourceId: "pivot-source-1"},
      definition: runtime.snapshot().document().pivotTables["pivot-1"].definition,
    })).status).toBe("committed");
  }
  expect((await runtime.execute({kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Amounts", zIndex: 0,
    anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: shared ? ["pivot-1", "pivot-2"] : ["pivot-1"], presentation: "list"}}})).status).toBe("committed");
  expect((await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: []})).status).toBe("committed");
  const doc = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  if (protectedOwner) doc.sheets[protectedOwner === "object" ? "sheet-1" : "sheet-2"].protection = {permissions: {...defaults, editObjects: false, pivotTables: false}};
  const loaded = loadWorkbookRuntime(doc, {}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected fixture load");
  return loaded.runtime;
}

it("deletes a slicer, clears its filter and refreshes a manual Pivot atomically with exact history", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "9"}]});
  const before = runtime.snapshot().document(), observations: unknown[] = [];
  runtime.subscribe(() => observations.push(runtime.snapshot().document()));
  const result = await runtime.execute({kind: "slicer.delete", objectIds: ["object-1", "object-1"]});
  expect(result.status).toBe("committed"); expect(observations).toHaveLength(1);
  const after = runtime.snapshot().document();
  expect(after.sheetObjects).toEqual({}); expect(after.pivotTables["pivot-1"].definition.filters).toEqual([]);
  expect(runtime.snapshot().cells("sheet-2", {start: {row: 0, col: 0}, end: {row: 5, col: 5}}).map(entry => entry.cell.value)).toContainEqual({kind: "number", value: 16});
  expect(observations[0]).toEqual(after);
  expect(loadWorkbookRuntime(after, {}, () => {}).status).toBe("loaded");
  if (result.status !== "committed") throw new Error("Expected commit");
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
});

it("rolls back slicer and Pivot edits when a later batch member fails", async () => {
  const runtime = await fixture(), before = runtime.snapshot();
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "slicer.delete", objectIds: ["object-1"]}, {kind: "chart.delete", objectIds: ["missing"]},
  ]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute({kind: "slicer.delete", objectIds: []})).status).toBe("unchanged");
  expect(await runtime.execute({kind: "slicer.delete", objectIds: ["missing"]})).toMatchObject({status: "rejected", code: "invalidSlicerDeletion"});
});

it("honors protection on the object owner and each affected Pivot owner", async () => {
  for (const owner of ["object", "pivot"] as const) {
    const runtime = await fixture(owner), before = runtime.snapshot();
    expect(await runtime.execute({kind: "slicer.delete", objectIds: ["object-1"]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
    await runtime.execute({kind: "sheet.unprotect", sheetId: owner === "object" ? "sheet-1" : "sheet-2"});
    expect((await runtime.execute({kind: "slicer.delete", objectIds: ["object-1"]})).status).toBe("committed");
  }
});


it("refreshes every connected manual report in one publication", async () => {
  const runtime = await fixture(undefined, true);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "9"}]});
  const before = runtime.snapshot().document(); let publications = 0;
  runtime.subscribe(() => publications++);
  const outcome = await runtime.execute({kind: "slicer.delete", objectIds: ["object-1"]});
  expect(outcome.status).toBe("committed"); expect(publications).toBe(1);
  const after = runtime.snapshot().document();
  for (const id of ["pivot-1", "pivot-2"]) {
    expect(after.pivotTables[id].definition.filters).toEqual([]);
    expect(after.results.pivots[id].sourceSnapshot.records).toMatchObject([{amount: {kind: "number", value: 9}}, {amount: {kind: "number", value: 7}}]);
  }
  expect(loadWorkbookRuntime(after, {}, () => {}).status).toBe("loaded");
  if (outcome.status !== "committed") throw new Error("Expected commit");
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
});

it("retains the slicer and every report when one refreshed result collides with authored data", async () => {
  const runtime = await fixture(undefined, true), initial = runtime.snapshot();
  const trial = loadWorkbookRuntime(initial.document(), {}, () => {});
  if (trial.status !== "loaded") throw new Error("Expected load");
  expect((await trial.runtime.execute({kind: "slicer.delete", objectIds: ["object-1"]})).status).toBe("committed");
  const expanded = trial.runtime.snapshot().cells("sheet-3", {start: {row: 0, col: 0}, end: {row: 10, col: 5}});
  const target = expanded.find(entry => !initial.cell("sheet-3", entry));
  if (!target) throw new Error("Expected report expansion");
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-3", writes: [{row: target.row, col: target.col, input: "Block expansion"}]})).status).toBe("committed");
  const before = runtime.snapshot(); let publications = 0;
  runtime.subscribe(() => publications++);
  expect((await runtime.execute({kind: "slicer.delete", objectIds: ["object-1"]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  expect(loadWorkbookRuntime(before.document(), {}, () => {}).status).toBe("loaded");
  await runtime.execute({kind: "cells.write", sheetId: "sheet-3", writes: [{row: target.row, col: target.col, input: ""}]});
  expect((await runtime.execute({kind: "slicer.delete", objectIds: ["object-1"]})).status).toBe("committed");
});
