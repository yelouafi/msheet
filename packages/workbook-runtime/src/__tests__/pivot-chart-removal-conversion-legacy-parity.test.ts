import {detachData} from "../internal/detach-data";
import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type ChartDefinition} from "../index";
const sourceSheet = "sheet-1", reportSheet = "sheet-2", pivotId = "pivot-1", chartId = "object-1";
const fields = [1, 2, 3].map(n => `pivot-chart-source:field:${n}`);
async function commit(runtime: ReturnType<typeof createWorkbookRuntime>, command: WorkbookCommand) {
  const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result)); return result;
}
async function fixture(chartSheet = reportSheet, anchor = {row: 2, col: 6}) {
  const runtime = createWorkbookRuntime({rows: 30, cols: 14}, () => {});
  await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
  await commit(runtime, {kind: "cells.write", sheetId: sourceSheet, writes: [["Region", "Product", "Sales"], ["East", "Apples", "10"], ["East", "Pears", "20"], ["West", "Apples", "5"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await commit(runtime, {kind: "pivot.create", name: "PivotTable 1", sheetId: reportSheet, anchor: {row: 2, col: 0},
    source: {kind: "range", sheetId: sourceSheet, range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: fields},
    definition: {rowFieldIds: [fields[0]], columnFieldIds: [fields[1]], filters: [], measures: [{id: "sales-sum", sourceFieldId: fields[2], caption: "Sum of Sales", summarizeBy: "sum"}]}});
  await commit(runtime, {kind: "chart.create", definition: {sheetId: chartSheet, name: "PivotChart 1", zIndex: 1,
    anchor: {cell: anchor, offsetX: 0, offsetY: 0, height: 340, width: 520},
    chart: {type: "column", pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: pivotId, orientation: "columns"}}}});
  return runtime;
}
function chart(runtime: ReturnType<typeof createWorkbookRuntime>) {
  const object = runtime.snapshot().document().sheetObjects[chartId];
  if (object.kind !== "chart") throw Error("Missing chart"); return object;
}
function chartDefinition(runtime: ReturnType<typeof createWorkbookRuntime>) {const {id: _id, kind: _kind, ...result} = chart(runtime); return detachData<ChartDefinition>(result);}
const data = (runtime: ReturnType<typeof createWorkbookRuntime>) => runtime.snapshot().chartData(chartId)!;
async function history(runtime: ReturnType<typeof createWorkbookRuntime>, before: ReturnType<ReturnType<typeof createWorkbookRuntime>["snapshot"]>, outcome: Awaited<ReturnType<typeof commit>>) {
  const after = runtime.snapshot().document(), resolved = data(runtime);
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(outcome.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after); expect(data(runtime)).toEqual(resolved);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {}); expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); expect(loaded.runtime.snapshot().chartData(chartId)).toEqual(resolved); loaded.runtime.dispose();}
}
it("removes the original externally hosted PivotChart when its report sheet is deleted", async () => {
  const runtime = await fixture(sourceSheet, {row: 8, col: 5});
  try {
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    expect(data(runtime)).not.toBeNull();
    const removed = await commit(runtime, {kind: "sheet.delete", sheetId: reportSheet}); stop(); expect(notify).toHaveBeenCalledOnce();
    expect(runtime.snapshot().document().pivotTables[pivotId]).toBeUndefined();
    expect(runtime.snapshot().document().sheetObjects[chartId]).toBeUndefined(); expect(data(runtime)).toBeNull();
    expect(runtime.snapshot().sheet(sourceSheet).id).toBe(sourceSheet);
    await history(runtime, before, removed);
  } finally {runtime.dispose();}
});
it("rejects original PivotChart category, series-order and range-source overrides until conversion", async () => {
  const runtime = await fixture();
  try {
    const original = chartDefinition(runtime), source = {kind: "range" as const, orientation: "columns" as const,
      range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, sheetId: sourceSheet};
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    const forbidden = [
      {...original.chart, categorySource: {range: {start: {row: 1, col: 0}, end: {row: 2, col: 0}}, sheetId: sourceSheet}},
      {...original.chart, series: [{sourceIndex: 1}, {sourceIndex: 0}]},
      {...original.chart, source},
    ];
    for (const spec of forbidden) {
      expect((await runtime.execute({kind: "chart.update", objectId: chartId, definition: {...original, chart: spec}})).status).toBe("rejected");
      expect(runtime.snapshot()).toBe(before);
    }
    stop(); expect(notify).not.toHaveBeenCalled();
    const converted = await commit(runtime, {kind: "chart.update", objectId: chartId, definition: {...original, chart: {...original.chart, pivotChart: false}}});
    expect(chart(runtime).chart?.pivotChart).toBe(false); await history(runtime, before, converted);
    const rangeBefore = runtime.snapshot(), changed = await commit(runtime, {kind: "chart.update", objectId: chartId, definition: {...chartDefinition(runtime), chart: {...chartDefinition(runtime).chart, source}}});
    expect(chart(runtime).chart?.source).toEqual(source); expect(data(runtime)).not.toBeNull(); await history(runtime, rangeBefore, changed);
  } finally {runtime.dispose();}
});
it.each(["valuesSource", "xValuesSource", "bubbleSizeSource", "nameSource"] as const)("rejects new PivotChart %s overrides without installing a create or update", async key => {
  const runtime = await fixture();
  try {
    const original = chartDefinition(runtime), before = runtime.snapshot();
    const reference = key === "nameSource" ? {sheetId: sourceSheet, cell: {row: 0, col: 2}}
      : {sheetId: sourceSheet, range: {start: {row: 1, col: 2}, end: {row: 3, col: 2}}};
    const definition = {...original, chart: {...original.chart, series: [{sourceIndex: 0, [key]: reference}]}};
    for (const command of [{kind: "chart.create" as const, definition}, {kind: "chart.update" as const, objectId: chartId, definition}]) {
      expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "invalidChart"}); expect(runtime.snapshot()).toBe(before);
    }
  } finally {runtime.dispose();}
});
it("ignores the original invalid persisted PivotChart category and series range overrides when resolving data", async () => {
  const runtime = await fixture();
  try {
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const stored = document.sheetObjects[chartId];
    stored.chart = {...stored.chart, categorySource: {range: {start: {row: 1, col: 1}, end: {row: 3, col: 1}}, sheetId: sourceSheet},
      series: [{sourceIndex: 1, valuesSource: {range: {start: {row: 1, col: 2}, end: {row: 3, col: 2}}, sheetId: sourceSheet}}, {sourceIndex: 0}]};
    const loaded = loadWorkbookRuntime(document, {}, () => {}); expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      const resolved = loaded.runtime.snapshot().chartData(chartId)!;
      expect(resolved.categories.map(category => category.text)).toEqual(["East", "West"]);
      expect(resolved.series.map(series => ({name: series.name, values: series.points.map(point => point.y.numericValue)}))).toEqual([
        {name: "Apples", values: [10, 5]}, {name: "Pears", values: [20, null]},
      ]);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
