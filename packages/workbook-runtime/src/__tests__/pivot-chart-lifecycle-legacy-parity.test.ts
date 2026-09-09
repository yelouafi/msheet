import {detachData} from "../internal/detach-data";
import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type ChartDefinition} from "../index";
const sourceSheet = "sheet-1", reportSheet = "sheet-2", pivotId = "pivot-1", chartId = "object-1";
const fields = [1, 2, 3].map(n => `pivot-chart-source:field:${n}`);
async function commit(runtime: ReturnType<typeof createWorkbookRuntime>, command: WorkbookCommand) {
  const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result)); return result;
}
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 30, cols: 14}, () => {});
  await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
  await commit(runtime, {kind: "cells.write", sheetId: sourceSheet, writes: [["Region", "Product", "Sales"], ["East", "Apples", "10"], ["East", "Pears", "20"], ["West", "Apples", "5"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await commit(runtime, {kind: "pivot.create", name: "PivotTable 1", sheetId: reportSheet, anchor: {row: 2, col: 0},
    source: {kind: "range", sheetId: sourceSheet, range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: fields},
    definition: {rowFieldIds: [fields[0]], columnFieldIds: [fields[1]], filters: [], measures: [{id: "sales-sum", sourceFieldId: fields[2], caption: "Sum of Sales", summarizeBy: "sum"}]}});
  await commit(runtime, {kind: "chart.create", definition: {sheetId: reportSheet, name: "PivotChart 1", zIndex: 1,
    anchor: {cell: {row: 2, col: 6}, offsetX: 0, offsetY: 0, height: 340, width: 520},
    chart: {type: "column", pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: pivotId, orientation: "columns"}}}});
  return runtime;
}
function chart(runtime: ReturnType<typeof createWorkbookRuntime>) {
  const object = runtime.snapshot().document().sheetObjects[chartId];
  if (object.kind !== "chart") throw Error("Missing chart"); return object;
}
function chartDefinition(runtime: ReturnType<typeof createWorkbookRuntime>) {const {id: _id, kind: _kind, ...result} = chart(runtime); return detachData<ChartDefinition>(result);}
const data = (runtime: ReturnType<typeof createWorkbookRuntime>) => runtime.snapshot().chartData(chartId)!;
const values = (runtime: ReturnType<typeof createWorkbookRuntime>) => data(runtime).series.map(series => ({name: series.name, values: series.points.map(point => point.y.numericValue)}));
async function history(runtime: ReturnType<typeof createWorkbookRuntime>, before: ReturnType<ReturnType<typeof createWorkbookRuntime>["snapshot"]>, outcome: Awaited<ReturnType<typeof commit>>) {
  const after = runtime.snapshot().document(), resolved = data(runtime);
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(outcome.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after); expect(data(runtime)).toEqual(resolved);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {}); expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); expect(loaded.runtime.snapshot().chartData(chartId)).toEqual(resolved); loaded.runtime.dispose();}
}
it("projects original PivotChart detail series without totals and follows refresh and column removal", async () => {
  const runtime = await fixture();
  try {
    expect(chart(runtime)).toMatchObject({kind: "chart", name: "PivotChart 1", chart: {pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: pivotId}}});
    expect(data(runtime).categories.map(category => category.text)).toEqual(["East", "West"]);
    expect(values(runtime)).toEqual([{name: "Apples", values: [10, 5]}, {name: "Pears", values: [20, null]}]);
    await commit(runtime, {kind: "cells.write", sheetId: sourceSheet, writes: [{row: 1, col: 2, input: "15"}]});
    const before = runtime.snapshot(), refreshed = await commit(runtime, {kind: "pivot.refresh", pivotIds: [pivotId]});
    expect(values(runtime)[0].values).toEqual([15, 5]); await history(runtime, before, refreshed);
    const reshapeBefore = runtime.snapshot(), definition = reshapeBefore.document().pivotTables[pivotId].definition;
    const reshaped = await commit(runtime, {kind: "pivot.setDefinitions", updates: [{pivotId, definition: {...definition, columnFieldIds: []}}]});
    expect(data(runtime).categories.map(category => category.text)).toEqual(["East", "West"]);
    expect(values(runtime)).toEqual([{name: "Sum of Sales", values: [35, 5]}]); await history(runtime, reshapeBefore, reshaped);
  } finally {runtime.dispose();}
});
it("retains original per-member presentation when a filter moves Pears from the second series to the first", async () => {
  const runtime = await fixture();
  try {
    const initial = data(runtime), apple = initial.series.find(series => series.name === "Apples")!, pear = initial.series.find(series => series.name === "Pears")!;
    expect(apple.semanticKey).toBeTruthy(); expect(pear.semanticKey).toBeTruthy();
    const series = [{color: "#111111", name: "Apple override", semanticKey: apple.semanticKey, sourceIndex: apple.sourceIndex, style: {line: {dash: "dash" as const, width: 7}}},
      {axisGroup: "secondary" as const, chartType: "line" as const, color: "#222222", name: "Pear override", semanticKey: pear.semanticKey, sourceIndex: pear.sourceIndex, style: {line: {dash: "dot" as const, width: 3}}}];
    await commit(runtime, {kind: "chart.update", objectId: chartId, definition: {...chartDefinition(runtime), chart: {...chartDefinition(runtime).chart, series}}});
    const before = runtime.snapshot(), definition = before.document().pivotTables[pivotId].definition;
    const filtered = await commit(runtime, {kind: "pivot.setDefinitions", updates: [{pivotId, definition: {...definition, filters: [{fieldId: fields[1], id: "only-pears", items: ["Pears"], kind: "items", mode: "include"}]}}]});
    expect(data(runtime).series).toHaveLength(1);
    expect(data(runtime).series[0]).toMatchObject({axisGroup: "secondary", chartType: "line", color: "#222222", name: "Pear override", presentationIndex: 1, semanticKey: pear.semanticKey, sourceIndex: 0});
    expect(values(runtime)).toEqual([{name: "Pear override", values: [20]}]); expect(chart(runtime).chart?.series).toEqual(series);
    await history(runtime, before, filtered);
  } finally {runtime.dispose();}
});
it("keeps original stale presentation overrides editable after reshaping fields", async () => {
  const runtime = await fixture();
  try {
    const series = [{color: "#4285f4", sourceIndex: 0}, {color: "#ea4335", sourceIndex: 1}];
    await commit(runtime, {kind: "chart.update", objectId: chartId, definition: {...chartDefinition(runtime), chart: {...chartDefinition(runtime).chart, series}}});
    await commit(runtime, {kind: "pivot.setDefinitions", updates: [{pivotId, definition: {...runtime.snapshot().document().pivotTables[pivotId].definition, columnFieldIds: []}}]});
    expect(data(runtime).series).toHaveLength(1);
    const before = runtime.snapshot(), updated = await commit(runtime, {kind: "chart.update", objectId: chartId, definition: {...chartDefinition(runtime), chart: {...chartDefinition(runtime).chart, title: "Reshaped sales"}}});
    expect(chart(runtime).chart).toMatchObject({series, title: "Reshaped sales"}); await history(runtime, before, updated);
  } finally {runtime.dispose();}
});
it("formats original date, currency, percentage and boolean PivotChart categories", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 12}, () => {});
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    await commit(runtime, {kind: "cells.write", sheetId: sourceSheet, writes: [["Date", "Amount", "Rate", "Active", "Sales"], ["2026-01-01", "1234.5", "0.25", "TRUE", "10"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await commit(runtime, {kind: "cells.format", sheetId: sourceSheet, writes: [{row: 1, col: 0, format: {displayFormat: "yyyy-mm-dd"}}, {row: 1, col: 1, format: {displayFormat: '"$"#,##0.00'}}, {row: 1, col: 2, format: {displayFormat: "0.00%"}}]});
    const ids = [1, 2, 3, 4, 5].map(n => `formatted-pivot-chart-source:field:${n}`);
    await commit(runtime, {kind: "pivot.create", name: "PivotTable 1", sheetId: reportSheet, anchor: {row: 2, col: 0},
      source: {kind: "range", sheetId: sourceSheet, range: {start: {row: 0, col: 0}, end: {row: 1, col: 4}}, fieldIds: ids},
      definition: {rowFieldIds: ids.slice(0, 4), columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: ids[4], caption: "Sales", summarizeBy: "sum"}]}});
    const before = runtime.snapshot(), created = await commit(runtime, {kind: "chart.create", definition: {sheetId: reportSheet, name: "PivotChart 1", zIndex: 1,
      anchor: {cell: {row: 2, col: 7}, offsetX: 0, offsetY: 0, height: 340, width: 520},
      chart: {type: "column", pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: pivotId, orientation: "columns"}}}});
    expect(data(runtime).categories.map(category => category.text)).toEqual(["2026-01-01 / $1,234.50 / 25.00% / TRUE"]);
    const {formatPivotMemberValue} = await import("@msheet/pivot"), {numberBackend} = await import("@msheet/core/numeric");
    expect(formatPivotMemberValue(numberBackend.fromNumber(1234.5), numberBackend, {id: "amount", kind: "number", name: "Amount", displayFormat: "#,##0.00"},
      {decimalSeparator: ",", locale: "fr-FR", thousandsSeparator: "."})).toBe("1.234,50");
    await history(runtime, before, created);
  } finally {runtime.dispose();}
});
