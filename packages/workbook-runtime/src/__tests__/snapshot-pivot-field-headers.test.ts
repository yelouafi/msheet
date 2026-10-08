import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {createWorkbookSnapshot} from "../create-workbook-snapshot";
import {createFormulaEnvironment} from "../formula-environment";
import {resolveCalculationLimits} from "../model/calculation-limits";
const range = {start: {row: 0, col: 0}, end: {row: 39, col: 19}};
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 40, cols: 20}, error => {throw error;});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [["Region", "City", "Sales"], ["East", "Boston", "20"], ["West", "Miami", "30"]]
    .flatMap((values, row) => values.map((input, col) => ({row, col, input})))});
  await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 10, col: 5},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: ["region", "city", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region", "city"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
  return runtime;
}
it("reads retained header identities across layout, source and placement changes", async () => {
  const runtime = await fixture(), before = runtime.snapshot(), headers = before.pivotFieldHeaders("sheet-1", range);
  expect(headers).toEqual([
    {pivotId: "pivot-1", row: 10, col: 5, fieldId: "region", fieldIds: ["region"], label: "Region", axis: "row"},
    {pivotId: "pivot-1", row: 10, col: 6, fieldId: "city", fieldIds: ["city"], label: "City", axis: "row"},
  ]);
  expect(Object.isFrozen(headers[0].fieldIds)).toBe(true);
  expect(before.pivotFieldHeaders("sheet-1", {start: {row: 10, col: 6}, end: {row: 10, col: 6}})).toEqual([headers[1]]);
  expect(before.pivotFieldHeaders("sheet-1", {start: {row: 11, col: 5}, end: {row: 13, col: 7}})).toEqual([]);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Changed source"}]});
  expect(runtime.snapshot().pivotFieldHeaders("sheet-1", range)).toEqual(headers);
  await runtime.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId: "sheet-1", anchor: {row: 20, col: 8}}]});
  expect(runtime.snapshot().pivotFieldHeaders("sheet-1", range).map(header => [header.row, header.col])).toEqual([[20, 8], [20, 9]]);
  expect(before.pivotFieldHeaders("sheet-1", range)).toEqual(headers);
  const definition = before.pivotEditor("pivot-1")!.report.definition;
  await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition, reportLayout: "compact"}}]});
  expect(runtime.snapshot().pivotFieldHeaders("sheet-1", range)).toMatchObject([{axis: "row", label: "Row Labels", fieldIds: ["region", "city"]}]);
  await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition, rowFieldIds: ["region"], columnFieldIds: ["city"]}}]});
  expect(runtime.snapshot().pivotFieldHeaders("sheet-1", range).map(header => [header.axis, header.fieldId])).toEqual([["column", "city"], ["row", "region"]]);
  expect(() => before.pivotFieldHeaders("missing", range)).toThrow();
  expect(() => before.pivotFieldHeaders("sheet-1", {...range, sheet: "Sheet1"})).toThrow();
  expect(() => before.pivotFieldHeaders("sheet-1", {start: {row: -1, col: 0}, end: {row: 0, col: 0}})).toThrow();
  runtime.dispose();
});
it("never publishes a partial header index and bounds cached reads", async () => {
  const runtime = await fixture(), version = runtime.read(), environment = createFormulaEnvironment([]);
  const limited = createWorkbookSnapshot(version, resolveCalculationLimits({maxCellReads: 2}), environment);
  expect(() => limited.pivotFieldHeaders("sheet-1", range)).toThrow("maxCellReads");
  const headers = runtime.snapshot().pivotFieldHeaders("sheet-1", range);
  expect(headers).toHaveLength(2);
  const cached = createWorkbookSnapshot(version, resolveCalculationLimits({maxCellReads: 3, maxMaterializedCells: 4}), environment);
  expect(cached.pivotFieldHeaders("sheet-1", range)).toEqual(headers);
  const short = createWorkbookSnapshot(version, resolveCalculationLimits({maxMaterializedCells: 3}), environment);
  expect(() => short.pivotFieldHeaders("sheet-1", range)).toThrow("maxMaterializedCells");
  expect(runtime.read()).toBe(version); runtime.dispose();
});
