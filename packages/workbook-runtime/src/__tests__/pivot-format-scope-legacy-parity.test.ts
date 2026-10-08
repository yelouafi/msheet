import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookSnapshot} from "../index";
import type {CellRange} from "@msheet/core/types";
const sheetId = "sheet-2", pivotId = "pivot-1", measureId = "sales-total";
const scope = {kind: "pivotTableValues" as const, pivotTableId: pivotId, measureId};
const definition = {rowFieldIds: ["region", "product"], columnFieldIds: [], filters: [], reportLayout: "compact" as const,
  measures: [{id: measureId, sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum" as const}]};
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 40, cols: 12}, () => {});
  const commit = async (command: WorkbookCommand) => expect((await runtime.execute(command)).status).toBe("committed");
  await commit({kind: "sheet.create", name: "Report"});
  await commit({kind: "cells.write", sheetId: "sheet-1", writes: [["Region", "Product", "Sales"], ["North", "A", "10"], ["North", "B", "20"], ["South", "A", "30"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await commit({kind: "pivot.create", name: "Sales Pivot", sheetId, anchor: {row: 1, col: 1}, definition,
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: ["region", "product", "sales"], refreshPolicy: "manual"}});
  const addRule = (value = 15) => commit({kind: "conditionalFormat.create", sheetId, definition: {scope, ranges: [],
    condition: {type: "cellValue", operator: "greaterThan", value}, format: {bgColor: "#ffcccc"}}});
  return {runtime, commit, addRule};
}
function measureCells(snapshot: WorkbookSnapshot, id = pivotId) {
  const report = snapshot.pivotReports().find(report => report.id === id)!;
  return snapshot.document().results.pivots[id].layout.cells.filter(cell => cell.coordinates?.measureId === measureId)
    .map(cell => ({row: report.anchor.row + cell.offset.row, col: report.anchor.col + cell.offset.col}));
}
function expanded(ranges: readonly CellRange[]) {
  const cells: string[] = [];
  for (const range of ranges) for (let row = range.start.row; row <= range.end.row; row++)
    for (let col = range.start.col; col <= range.end.col; col++) cells.push(`${row},${col}`);
  return cells.sort();
}
const expectedCells = (snapshot: WorkbookSnapshot, id = pivotId) => measureCells(snapshot, id).map(cell => `${cell.row},${cell.col}`).sort();
const rules = (snapshot: WorkbookSnapshot, sheet = sheetId) => snapshot.sheet(sheet).conditionalFormats ?? [];
it("materializes the original measure scope through tabular layout, cross-sheet movement and deletion", async () => {
  const f = await fixture(), initial = f.runtime.snapshot(), cells = measureCells(initial);
  expect(cells.length).toBeGreaterThan(0);
  expect(initial.conditionalFormatPivotScope({sheetId, cell: cells[0]})).toEqual({scope, pivotTableName: "Sales Pivot", measureCaption: "Sum of Sales"});
  await f.addRule(); expect(expanded(rules(f.runtime.snapshot())[0].ranges)).toEqual(expectedCells(initial));
  await f.commit({kind: "pivot.setDefinitions", updates: [{pivotId, definition: {...definition, reportLayout: "tabular"}}]});
  const tabular = f.runtime.snapshot(); expect(measureCells(tabular)).not.toEqual(cells);
  expect(expanded(rules(tabular)[0].ranges)).toEqual(expectedCells(tabular));
  await f.commit({kind: "sheet.create", name: "Destination"});
  await f.commit({kind: "pivot.setPlacements", updates: [{pivotId, sheetId: "sheet-3", anchor: {row: 3, col: 4}}]});
  const moved = f.runtime.snapshot(); expect(rules(moved)).toEqual([]);
  expect(rules(moved, "sheet-3")[0].scope).toEqual(scope);
  expect(expanded(rules(moved, "sheet-3")[0].ranges)).toEqual(expectedCells(moved));
  await f.commit({kind: "pivot.delete", pivotIds: [pivotId]}); expect(rules(f.runtime.snapshot(), "sheet-3")).toEqual([]);
});
it("duplicates scoped rules with independent identity and preserves the copy when the original is deleted", async () => {
  const f = await fixture(); await f.addRule(); const original = rules(f.runtime.snapshot())[0];
  await f.commit({kind: "pivot.duplicate", pivotId, name: "Copy", sheetId, anchor: {row: 15, col: 1}});
  const snapshot = f.runtime.snapshot(), copied = snapshot.pivotReports().find(report => report.id !== pivotId)!;
  const both = rules(snapshot); expect(both).toHaveLength(2);
  expect(both[0]).toMatchObject({id: original.id, scope});
  expect(both[1]).toMatchObject({scope: {...scope, pivotTableId: copied.id}, condition: original.condition, format: original.format});
  expect(both[1].id).not.toBe(original.id); expect(expanded(both[1].ranges)).toEqual(expectedCells(snapshot, copied.id));
  await f.commit({kind: "pivot.delete", pivotIds: [pivotId]});
  expect(rules(f.runtime.snapshot())).toMatchObject([{id: both[1].id, scope: {...scope, pivotTableId: copied.id}}]);
});
it("does not strand a report identity when copying two scoped rules exhausts rule identities", async () => {
  const f = await fixture(); await f.addRule(10); await f.addRule(20);
  const document = JSON.parse(JSON.stringify(f.runtime.snapshot().document()));
  document.sheets[sheetId].conditionalFormats[0].id = `rule-${Number.MAX_SAFE_INTEGER - 2}`;
  document.sheets[sheetId].conditionalFormats[1].id = "custom-last-scoped-rule";
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  const runtime = loaded.runtime, before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute({kind: "pivot.duplicate", pivotId, name: "Copy", sheetId, anchor: {row: 15, col: 1}})).toMatchObject({status: "rejected", code: "identityLimit"});
  expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  expect((await runtime.execute({kind: "pivot.create", name: "Unstranded Pivot", sheetId, anchor: {row: 15, col: 1}, definition,
    source: {kind: "existing", sourceId: before.pivotReports()[0].sourceId}})).status).toBe("committed");
  expect(runtime.snapshot().pivotReports().find(report => report.name === "Unstranded Pivot")?.id).toBe("pivot-2");
});
it("clears the whole semantic rule when one materialized value cell is cleared", async () => {
  const f = await fixture(); await f.addRule(); const cell = measureCells(f.runtime.snapshot())[0];
  await f.commit({kind: "conditionalFormat.clearRanges", sheetId, ranges: [{start: cell, end: cell}]});
  expect(rules(f.runtime.snapshot())).toEqual([]);
});
it("restores the semantic target and exact materialized values from a committed host save", async () => {
  const f = await fixture(); let saved: unknown;
  const unsubscribe = f.runtime.subscribe(commit => {saved = JSON.parse(JSON.stringify(commit.after.document()));});
  await f.addRule();
  const loaded = loadWorkbookRuntime(saved, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  const restored = loaded.runtime.snapshot(); expect(rules(restored)[0].scope).toEqual(scope);
  expect(expanded(rules(restored)[0].ranges)).toEqual(expectedCells(restored)); unsubscribe();
});
