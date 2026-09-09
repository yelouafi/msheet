import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1", pivotId = "pivot-1";
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const outcome = await runtime.execute(command); expect(outcome.status, JSON.stringify(outcome)).toBe("committed"); if (outcome.status !== "committed") throw Error("Expected commit"); return outcome;
}
async function fixture(rows: string[][]) {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: rows.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))}); return runtime;
}
function reload(runtime: WorkbookRuntime, check: (runtime: WorkbookRuntime) => void) {
  check(runtime); const document = JSON.parse(JSON.stringify(runtime.snapshot().document())), loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error("Expected reload");
  try {expect(loaded.runtime.snapshot().document()).toEqual(document); check(loaded.runtime);} finally {loaded.runtime.dispose();}
}
it("persists the original suppressed repeated labels and their owned blank cells", async () => {
  const runtime = await fixture([["Region", "City", "Sales"], ["East", "Boston", "20"], ["East", "Cambridge", "10"], ["West", "Miami", "30"]]), fields = [1, 2, 3].map(index => `item-label-source:field:${index}`);
  try {
    await commit(runtime, {kind: "pivot.create", name: "Unrepeated Labels", sheetId, anchor: {row: 6, col: 0}, source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: fields},
      definition: {rowFieldIds: fields.slice(0, 2), columnFieldIds: [], filters: [], reportLayout: "tabular", repeatItemLabels: false, measures: [{id: "item-label-sales", sourceFieldId: fields[2], caption: "Sum of Sales", summarizeBy: "sum"}]}});
    reload(runtime, current => {
      expect(current.snapshot().document().pivotTables[pivotId].definition).toMatchObject({reportLayout: "tabular", repeatItemLabels: false});
      expect(current.snapshot().document().results.pivots[pivotId].layout).toMatchObject({width: 3, height: 5});
      expect(current.snapshot().cell(sheetId, {row: 7, col: 0})?.value).toBe("East"); expect(current.snapshot().cell(sheetId, {row: 8, col: 0})?.value).toBeNull();
      expect(current.snapshot().cell(sheetId, {row: 8, col: 1})?.value).toBe("Cambridge"); expect(current.snapshot().cell(sheetId, {row: 8, col: 2})?.value).toEqual({kind: "number", value: 10});
    });
    const before = runtime.snapshot(); expect(await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 8, col: 0, input: "overwrite"}]})).toMatchObject({status: "rejected", code: "pivotResultCell"}); expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("persists the original no-data region while its channel filter excludes the value", async () => {
  const runtime = await fixture([["Region", "Channel", "Sales"], ["East", "Online", "10"], ["West", "Retail", "20"], ["North", "Online", "30"]]), fields = [1, 2, 3].map(index => `no-data-source:field:${index}`);
  const filters = [{id: "online-only", kind: "items" as const, fieldId: fields[1], mode: "include" as const, items: ["Online"]}];
  try {
    await commit(runtime, {kind: "pivot.create", name: "All Regions", sheetId, anchor: {row: 6, col: 0}, source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: fields},
      definition: {rowFieldIds: [fields[0]], columnFieldIds: [], filters, showItemsWithNoDataFieldIds: [fields[0]], measures: [{id: "no-data-sales", sourceFieldId: fields[2], caption: "Sum of Sales", summarizeBy: "sum"}]}});
    reload(runtime, current => {
      expect(current.snapshot().document().pivotTables[pivotId].definition.showItemsWithNoDataFieldIds).toEqual([fields[0]]);
      expect(current.snapshot().pivotEditor(pivotId)?.report.definition.filters).toEqual(filters);
      expect(current.snapshot().cell(sheetId, {row: 8, col: 0})?.value).toBe("West"); expect(current.snapshot().cell(sheetId, {row: 8, col: 1})?.value).toBeNull();
      expect(current.snapshot().document().results.pivots[pivotId].result.cells.find(cell => cell.role === "grandTotal")?.value).toEqual({kind: "number", value: 40});
    });
  } finally {runtime.dispose();}
});
it("persists the original green banded style in both definition and generated presentation", async () => {
  const runtime = await fixture([["Region", "Sales"], ["North", "10"], ["South", "20"]]), fields = [1, 2].map(index => `sales-source:field:${index}`);
  const style = {styleId: "mediumGreen" as const, showRowHeaders: true, showColumnHeaders: true, bandedRows: true, bandedColumns: true};
  try {
    await commit(runtime, {kind: "pivot.create", name: "Styled Sales", sheetId, anchor: {row: 5, col: 0}, source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: fields},
      definition: {rowFieldIds: [fields[0]], columnFieldIds: [], filters: [], style, measures: [{id: "sales-sum", sourceFieldId: fields[1], caption: "Sum of Sales", summarizeBy: "sum"}]}});
    reload(runtime, current => {
      expect(current.snapshot().document().pivotTables[pivotId].definition.style).toEqual(style);
      const styles = current.snapshot().pivotCellStyles(sheetId, {start: {row: 5, col: 0}, end: {row: 5, col: 0}});
      expect(styles).toHaveLength(1); expect(styles[0]).toMatchObject({row: 5, col: 0, pivotTableStyle: style});
      expect(current.snapshot().cell(sheetId, {row: 5, col: 0})?.value).toBe("Region");
    });
  } finally {runtime.dispose();}
});
