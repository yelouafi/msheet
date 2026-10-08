import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1", pivotId = "pivot-1", sourceId = "pivot-source-1", region = "sales-source:field:1", sales = "sales-source:field:2";
type Definition = Extract<WorkbookCommand, {kind: "pivot.create"}>["definition"];
const definition: Definition = {rowFieldIds: [region], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: sales, caption: "Sum of Sales", summarizeBy: "sum"}]};
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const outcome = await runtime.execute(command); expect(outcome.status, JSON.stringify(outcome)).toBe("committed"); if (outcome.status !== "committed") throw Error("Expected commit"); return outcome;
}
async function fixture(name: string, filters: Definition["filters"]) {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await commit(runtime, {kind: "pivot.create", name, sheetId, anchor: {row: 5, col: 0}, source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: [region, sales]}, definition: {...definition, filters}}); return runtime;
}
function check(runtime: WorkbookRuntime, filters: Definition["filters"], members: string[], total: number) {
  const document = runtime.snapshot().document(), result = document.results.pivots[pivotId].result;
  expect(document.pivotTables[pivotId].definition.filters).toEqual(filters); expect(result.rowTree.map(member => member.value)).toEqual(members);
  expect(result.cells.find(cell => cell.role === "grandTotal")?.value).toEqual({kind: "number", value: total});
}
async function persistedFilter(name: string, filters: Definition["filters"], members: string[], total: number, changedMembers: string[], changedTotal: number) {
  const runtime = await fixture(name, filters);
  try {
    check(runtime, filters, members, total);
    const saved = JSON.parse(JSON.stringify(runtime.snapshot().document())), loaded = loadWorkbookRuntime(saved, {}, () => {}); expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error("Expected reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(saved); check(loaded.runtime, filters, members, total);
      await commit(loaded.runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "30"}]});
      check(loaded.runtime, filters, members, total);
      const before = loaded.runtime.snapshot(), refreshed = await commit(loaded.runtime, {kind: "pivot.refresh", pivotIds: [pivotId]}), after = loaded.runtime.snapshot();
      check(loaded.runtime, filters, changedMembers, changedTotal);
      expect((await loaded.runtime.restore(refreshed.commit.history, "undo")).status).toBe("committed"); expect(loaded.runtime.snapshot().document()).toEqual(before.document());
      expect((await loaded.runtime.restore(refreshed.commit.history, "redo")).status).toBe("committed"); expect(loaded.runtime.snapshot().document()).toEqual(after.document());
      const again = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {}); expect(again.status).toBe("loaded"); if (again.status === "loaded") {try {check(again.runtime, filters, changedMembers, changedTotal);} finally {again.runtime.dispose();}}
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
}
it("persists the original case-insensitive label filter and reapplies it on refresh", async () => {
  await persistedFilter("Filtered Sales", [{id: "region-begins-n", kind: "label", fieldId: region, operator: "beginsWith", value: "n"}], ["North"], 10, ["North"], 30);
});
it("persists the original numeric value filter and reevaluates aggregate membership", async () => {
  await persistedFilter("Value Filtered Sales", [{id: "region-sales-over-15", kind: "value", fieldId: region, measureId: "sales-sum", operator: "greaterThan", value: {kind: "number", value: 15}}], ["South"], 20, ["North", "South"], 50);
});
it("persists the original top-one rank filter and changes its winner on refresh", async () => {
  await persistedFilter("Top Sales Region", [{id: "top-region-by-sales", kind: "rank", fieldId: region, measureId: "sales-sum", direction: "top", count: 1}], ["South"], 20, ["North"], 30);
});
it("restores the original removed report and source through command history", async () => {
  const runtime = await fixture("PivotTable1", []);
  try {
    const checkpoint = runtime.snapshot(), removed = await commit(runtime, {kind: "pivot.delete", pivotIds: [pivotId]});
    const removedSource = await commit(runtime, {kind: "pivot.deleteSources", sourceIds: [sourceId]}), after = runtime.snapshot();
    expect(runtime.snapshot().pivotEditor(pivotId)).toBeNull(); expect(runtime.snapshot().document().pivotSources[sourceId]).toBeUndefined(); expect(runtime.snapshot().cell(sheetId, {row: 5, col: 0})).toBeUndefined();
    expect((await runtime.restore(removedSource.commit.history, "undo")).status).toBe("committed"); expect((await runtime.restore(removed.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(checkpoint.document()); expect(runtime.snapshot().pivotEditor(pivotId)?.source.id).toBe(sourceId); check(runtime, [], ["North", "South"], 30);
    expect((await runtime.restore(removed.commit.history, "redo")).status).toBe("committed"); expect((await runtime.restore(removedSource.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after.document());
  } finally {runtime.dispose();}
});
