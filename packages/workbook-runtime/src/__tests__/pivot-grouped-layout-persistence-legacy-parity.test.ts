import {expect, it} from "vitest";
import {buildDateSerial} from "@msheet/core/temporal";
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
it("persists the original calendar grouping and reapplies it on refresh", async () => {
  const runtime = await fixture([["Date", "Sales"], [String(buildDateSerial(2024, 1, 5)), "10"], [String(buildDateSerial(2024, 4, 2)), "20"], [String(buildDateSerial(2025, 1, 10)), "30"]]);
  const date = "dated-sales-source:field:1", sales = "dated-sales-source:field:2", dateGroupings = [{fieldId: date, levels: ["year", "quarter", "month"] as ("year" | "quarter" | "month")[]}];
  const years = (runtime: WorkbookRuntime) => runtime.snapshot().document().results.pivots[pivotId].result.rowTree.map(member => member.value);
  try {
    await commit(runtime, {kind: "cells.format", sheetId, writes: [1, 2, 3].map(row => ({row, col: 0, format: {displayFormat: "yyyy-mm-dd"}}))});
    await commit(runtime, {kind: "pivot.create", name: "Sales by Calendar", sheetId, anchor: {row: 10, col: 0}, source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, fieldIds: [date, sales]},
      definition: {rowFieldIds: [date], columnFieldIds: [], filters: [], dateGroupings, measures: [{id: "dated-sales-sum", sourceFieldId: sales, caption: "Sum of Sales", summarizeBy: "sum"}]}});
    expect(years(runtime)).toEqual(["2024", "2025"]);
    expect(runtime.snapshot().pivotEditor(pivotId)?.retained?.fields.slice(-3)).toMatchObject([{name: "Years", dateGrouping: {level: "year"}}, {name: "Quarters", dateGrouping: {level: "quarter"}}, {name: "Months", dateGrouping: {level: "month"}}]);
    expect(runtime.snapshot().document().pivotTables[pivotId].definition.dateGroupings).toEqual(dateGroupings);
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: String(buildDateSerial(2026, 7, 8))}]});
    const before = runtime.snapshot(), refreshed = await commit(runtime, {kind: "pivot.refresh", pivotIds: [pivotId]}), after = runtime.snapshot();
    reload(runtime, current => {expect(years(current)).toEqual(["2024", "2025", "2026"]); expect(current.snapshot().pivotEditor(pivotId)?.report.definition.dateGroupings).toEqual(dateGroupings);});
    expect((await runtime.restore(refreshed.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(refreshed.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after.document());
  } finally {runtime.dispose();}
});
it("persists hidden grand totals while retaining the original semantic total", async () => {
  const runtime = await fixture([["Region", "Sales"], ["North", "10"], ["South", "20"]]), region = "sales-source:field:1", sales = "sales-source:field:2";
  try {
    await commit(runtime, {kind: "pivot.create", name: "No Grand Totals", sheetId, anchor: {row: 5, col: 0}, source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: [region, sales]},
      definition: {rowFieldIds: [region], columnFieldIds: [], filters: [], grandTotalMode: "off", measures: [{id: "sales-sum", sourceFieldId: sales, caption: "Sum of Sales", summarizeBy: "sum"}]}});
    reload(runtime, current => {
      const document = current.snapshot().document(), result = document.results.pivots[pivotId];
      expect(document.pivotTables[pivotId].definition.grandTotalMode).toBe("off"); expect(result.layout).toMatchObject({width: 2, height: 3});
      expect(result.result.cells.find(cell => cell.role === "grandTotal")?.value).toEqual({kind: "number", value: 30});
      expect(current.snapshot().cell(sheetId, {row: 8, col: 0})).toBeUndefined();
    });
  } finally {runtime.dispose();}
});
it("persists the original automatic regional subtotals", async () => {
  const runtime = await fixture([["Region", "City", "Sales"], ["North", "New York", "10"], ["North", "Boston", "20"], ["South", "Miami", "7"]]);
  const fields = [1, 2, 3].map(index => `subtotal-source:field:${index}`), subtotals = [{fieldId: fields[0], mode: "automatic" as const}];
  try {
    await commit(runtime, {kind: "pivot.create", name: "Regional Subtotals", sheetId, anchor: {row: 6, col: 0}, source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: fields},
      definition: {rowFieldIds: fields.slice(0, 2), columnFieldIds: [], filters: [], subtotals, measures: [{id: "subtotal-sales", sourceFieldId: fields[2], caption: "Sum of Sales", summarizeBy: "sum"}]}});
    reload(runtime, current => {
      expect(current.snapshot().document().pivotTables[pivotId].definition.subtotals).toEqual(subtotals);
      expect(current.snapshot().document().results.pivots[pivotId].layout).toMatchObject({width: 3, height: 7});
      expect(current.snapshot().cell(sheetId, {row: 9, col: 0})?.value).toBe("North Total"); expect(current.snapshot().cell(sheetId, {row: 9, col: 2})?.value).toEqual({kind: "number", value: 30});
    });
  } finally {runtime.dispose();}
});
it("persists the original compact report layout and nested label indentation", async () => {
  const runtime = await fixture([["Region", "City", "Sales"], ["East", "Boston", "20"], ["West", "Miami", "30"]]), fields = [1, 2, 3].map(index => `layout-source:field:${index}`);
  try {
    await commit(runtime, {kind: "cells.format", sheetId, writes: [{row: 8, col: 0, format: {bold: true}}]});
    await commit(runtime, {kind: "pivot.create", name: "Compact Sales", sheetId, anchor: {row: 6, col: 0}, source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: fields},
      definition: {rowFieldIds: fields.slice(0, 2), columnFieldIds: [], filters: [], reportLayout: "compact", measures: [{id: "layout-sales", sourceFieldId: fields[2], caption: "Sum of Sales", summarizeBy: "sum"}]}});
    reload(runtime, current => {
      expect(current.snapshot().document().pivotTables[pivotId].definition.reportLayout).toBe("compact");
      expect(current.snapshot().document().results.pivots[pivotId].layout).toMatchObject({width: 2, height: 6});
      expect(current.snapshot().cell(sheetId, {row: 6, col: 0})?.value).toBe("Row Labels"); expect(current.snapshot().cell(sheetId, {row: 7, col: 0})?.value).toBe("East");
      expect(current.snapshot().cell(sheetId, {row: 8, col: 0})).toMatchObject({value: "Boston", format: {indent: 3}});
      expect(current.snapshot().format(sheetId, {row: 8, col: 0})).toMatchObject({format: {indent: 3, bold: true}, hidden: false});
      expect(current.snapshot().cell(sheetId, {row: 8, col: 1})?.value).toEqual({kind: "number", value: 20});
    });
    expect(runtime.snapshot().cell(sheetId, {row: 8, col: 0})?.format).toMatchObject({bold: true, indent: 3});
    const before = runtime.snapshot(), copied = await commit(runtime, {kind: "range.copy", sourceSheetId: sheetId, sourceRange: {start: {row: 8, col: 0}, end: {row: 8, col: 1}}, targetSheetId: sheetId, targetStart: {row: 19, col: 5}}), after = runtime.snapshot();
    reload(runtime, current => {
      expect(current.snapshot().cell(sheetId, {row: 19, col: 5})).toMatchObject({value: "Boston", format: {bold: true, indent: 3}});
      expect(current.snapshot().cell(sheetId, {row: 19, col: 6})?.value).toEqual({kind: "number", value: 20});
    });
    expect((await runtime.restore(copied.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(copied.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after.document());
  } finally {runtime.dispose();}
});
