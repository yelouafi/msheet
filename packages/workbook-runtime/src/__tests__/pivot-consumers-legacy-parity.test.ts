import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {buildDateSerial} from "@msheet/core/temporal";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookSnapshot} from "../index";
const sourceSheet = "sheet-1", reportSheet = "sheet-2", pivotId = "pivot-1";
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const commit = async (command: WorkbookCommand) => expect((await runtime.execute(command)).status).toBe("committed");
  await commit({kind: "sheet.create", name: "Report"});
  await commit({kind: "cells.write", sheetId: sourceSheet, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await commit({kind: "pivot.create", name: "Sales", sheetId: reportSheet, anchor: {row: 2, col: 1},
    source: {kind: "range", sheetId: sourceSheet, fieldIds: ["region", "sales"], range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], grandTotalMode: "rowsAndColumns",
      measures: [{id: "sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]}});
  await commit({kind: "name.setPivotResult", name: "PivotReport", pivotId});
  const reshape = () => commit({kind: "pivot.setDefinitions", updates: [{pivotId,
    definition: {...runtime.snapshot().pivotEditor(pivotId)!.report.definition, grandTotalMode: "off"}}]});
  const move = () => commit({kind: "pivot.setPlacements", updates: [{pivotId, sheetId: sourceSheet, anchor: {row: 15, col: 3}}]});
  return {runtime, commit, reshape, move};
}
const reportName = (snapshot: WorkbookSnapshot) => Object.values(snapshot.namedRanges).find(name => name.name === "PivotReport");
it("keeps the original Pivot-backed name materialized across reshape, move, restoration and deletion", async () => {
  const {runtime, commit, reshape, move} = await fixture();
  await commit({kind: "cells.write", sheetId: sourceSheet, writes: [{row: 10, col: 0, input: "=SUM(PivotReport)"}]});
  const value = (snapshot: WorkbookSnapshot) => snapshot.cell(sourceSheet, {row: 10, col: 0})?.value;
  expect(reportName(runtime.snapshot())).toEqual({name: "PivotReport", scope: {kind: "workbook"}, sheetId: reportSheet, start: {row: 2, col: 1}, end: {row: 5, col: 2}, source: {kind: "pivotTableResult", pivotTableId: pivotId}});
  expect(value(runtime.snapshot())).toEqual({kind: "number", value: 60});
  await reshape(); expect(reportName(runtime.snapshot())?.end).toEqual({row: 4, col: 2});
  expect(value(runtime.snapshot())).toEqual({kind: "number", value: 30});
  await move();
  const moved = {sheetId: sourceSheet, start: {row: 15, col: 3}, end: {row: 17, col: 4}, source: {kind: "pivotTableResult", pivotTableId: pivotId}};
  expect(reportName(runtime.snapshot())).toMatchObject(moved); expect(value(runtime.snapshot())).toEqual({kind: "number", value: 30});
  const restored = loadWorkbookRuntime(runtime.snapshot().document(), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect(restored.status).toBe("loaded"); if (restored.status !== "loaded") return;
  expect(reportName(restored.runtime.snapshot())).toMatchObject(moved); expect(value(restored.runtime.snapshot())).toEqual({kind: "number", value: 30});
  expect((await restored.runtime.execute({kind: "pivot.delete", pivotIds: [pivotId]})).status).toBe("committed");
  expect(reportName(restored.runtime.snapshot())).toBeUndefined();
});
it("keeps ordinary chart source identity while consuming the reshaped, moved and persisted Pivot result", async () => {
  const {runtime, commit, reshape, move} = await fixture();
  let saved: unknown;
  const unsubscribe = runtime.subscribe(commit => {saved = JSON.parse(JSON.stringify(commit.after.document()));});
  const source = {kind: "pivotTableResult" as const, pivotTableId: pivotId, orientation: "columns" as const};
  await commit({kind: "chart.create", definition: {sheetId: sourceSheet, name: "Chart", zIndex: 0,
    anchor: {cell: {row: 6, col: 4}, offsetX: 0, offsetY: 0, width: 480, height: 300}, chart: {source}}});
  const chartData = (snapshot: WorkbookSnapshot) => {
    const data = snapshot.chartData("object-1")!;
    expect(data.kind).toBe("ordinary");
    return {categories: data.categories.map(item => item.text), series: data.series.map(series => ({name: series.name, values: series.points.map(point => point.y.numericValue)}))};
  };
  expect(chartData(runtime.snapshot())).toEqual({categories: ["North", "South", "Grand Total"], series: [{name: "Sum of Sales", values: [10, 20, 30]}]});
  await reshape();
  const expected = {categories: ["North", "South"], series: [{name: "Sum of Sales", values: [10, 20]}]};
  expect(chartData(runtime.snapshot())).toEqual(expected);
  await move();
  const object = runtime.snapshot().object("object-1");
  if (object?.kind !== "chart") throw new Error("Expected ordinary chart");
  expect(object.chart?.source).toEqual(source);
  expect(chartData(runtime.snapshot())).toEqual(expected);
  const restored = loadWorkbookRuntime(saved, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect(restored.status).toBe("loaded"); if (restored.status !== "loaded") return;
  expect(reportName(restored.runtime.snapshot())?.source).toEqual({kind: "pivotTableResult", pivotTableId: pivotId});
  const restoredObject = restored.runtime.snapshot().object("object-1");
  if (restoredObject?.kind !== "chart") throw new Error("Expected restored chart");
  expect(restoredObject.chart?.source).toEqual(source);
  expect(chartData(restored.runtime.snapshot())).toEqual(expected); unsubscribe();
});
it("creates the original date-only timeline and persists its quarter level on slicer infrastructure", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 14}, () => {});
  const commit = async (command: WorkbookCommand) => expect((await runtime.execute(command)).status).toBe("committed");
  const dates = [buildDateSerial(2024, 1, 5), buildDateSerial(2024, 2, 10), buildDateSerial(2024, 4, 2), buildDateSerial(2025, 1, 10)];
  await commit({kind: "cells.write", sheetId: sourceSheet, writes: [["Date", "Product", "Sales"],
    [String(dates[0]), "Apples", "10"], [String(dates[1]), "Pears", "20"], [String(dates[2]), "Apples", "30"], [String(dates[3]), "Pears", "40"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await commit({kind: "cells.format", sheetId: sourceSheet, writes: dates.map((_, index) => ({row: index + 1, col: 0, format: {displayFormat: "yyyy-mm-dd"}}))});
  await commit({kind: "pivot.create", name: "Timeline Report", sheetId: sourceSheet, anchor: {row: 8, col: 0},
    source: {kind: "range", sheetId: sourceSheet, fieldIds: ["date", "product", "sales"], range: {start: {row: 0, col: 0}, end: {row: 4, col: 2}}},
    definition: {rowFieldIds: ["product"], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]}});
  const sourceId = runtime.snapshot().pivotReports()[0].sourceId;
  const header = {sheetId: sourceSheet, name: "Timeline", zIndex: 0, anchor: {cell: {row: 8, col: 4}, offsetX: 0, offsetY: 0, width: 420, height: 190}};
  const slicer = {sourceId, fieldId: "product", pivotTableIds: [pivotId], presentation: "timeline" as const, timelineLevel: "month" as const};
  const before = runtime.snapshot();
  expect(await runtime.execute({kind: "slicer.create", definition: {...header, slicer}})).toMatchObject({status: "rejected", code: "invalidSlicer"});
  expect(runtime.snapshot()).toBe(before);
  await commit({kind: "slicer.create", definition: {...header, slicer: {...slicer, fieldId: "date"}}});
  expect(runtime.snapshot().object("object-1")).toMatchObject({kind: "slicer", slicer: {...slicer, fieldId: "date"}});
  let saved: unknown;
  const unsubscribe = runtime.subscribe(commit => {saved = JSON.parse(JSON.stringify(commit.after.document()));});
  await commit({kind: "slicer.setPresentation", objectId: "object-1", definition: {...header, presentation: "timeline", timelineLevel: "quarter"}});
  expect(runtime.snapshot().object("object-1")).toMatchObject({slicer: {presentation: "timeline", timelineLevel: "quarter"}});
  const restored = loadWorkbookRuntime(saved, {}, () => {});
  expect(restored.status).toBe("loaded"); if (restored.status !== "loaded") return;
  expect(restored.runtime.snapshot().object("object-1")).toMatchObject({slicer: {presentation: "timeline", timelineLevel: "quarter"}});
  unsubscribe();
});
