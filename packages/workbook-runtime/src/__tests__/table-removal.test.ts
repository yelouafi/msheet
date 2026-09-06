import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";
import { prepareWorkbookCommand } from "../prepare-command";
import { createFormulaEnvironment } from "../formula-environment";
import { resolveCalculationLimits } from "../model/calculation-limits";
import { ownData } from "../internal/owned-data";

const create = {kind: "table.create" as const, sheetId: "sheet-1", name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}};
const remove = {kind: "table.delete" as const, tableIds: ["table-1"]};
async function fixture() {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"},
      {row: 1, col: 1, input: "=[@Amount]*2"}, {row: 0, col: 4, input: "=SUM(Sales[Amount])"}, {row: 1, col: 4, input: '="Sales[Amount]"'}]}, create,
    {kind: "name.setFormula", name: "Revenue", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=SUM(Sales[Amount])"},
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 4, input: "=Revenue"}]},
  ]})).toMatchObject({status: "committed"});
  return runtime;
}
const value = (runtime: WorkbookRuntime, row: number, col: number) => readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells["sheet-1"], row, col);

it("removes table ownership but retains data, permanently breaks references and restores exact history", async () => {
  const runtime = await fixture(), before = runtime.read().state;
  const observations: unknown[] = []; const unsubscribe = runtime.subscribe(() => observations.push(value(runtime, 0, 4)));
  const result = await runtime.execute(remove);
  expect(result.status).toBe("committed"); if (result.status !== "committed") return;
  const after = runtime.read().state;
  expect(after.document.tables).toEqual({}); expect(after.identities).toBe(before.identities);
  expect(observations).toMatchObject([{value: {value: {kind: "error", type: "#REF!"}}}]);
  expect(value(runtime, 1, 1)).toMatchObject({value: {value: {kind: "error", type: "#REF!"}}});
  expect(value(runtime, 2, 4)).toMatchObject({value: {value: {kind: "error", type: "#REF!"}}});
  expect(value(runtime, 1, 4)).toMatchObject({value: {value: "Sales[Amount]"}});
  const preserved = readStoredCell<AuthoredCell>(after.document.sheets["sheet-1"].cells, 1, 0), original = readStoredCell<AuthoredCell>(before.document.sheets["sheet-1"].cells, 1, 0);
  if (!preserved.present || !original.present) throw new Error("Expected data cell");
  expect(preserved.value).toBe(original.value);
  unsubscribe();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  await runtime.execute(create);
  expect(value(runtime, 0, 4)).toMatchObject({value: {value: {kind: "error", type: "#REF!"}}});
});

it("rejects live Pivot sources and permits an explicit batched Pivot/table deletion", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    source: {kind: "table", tableId: "table-1"}, definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "column_1", caption: "Sum", summarizeBy: "sum"}]}});
  const before = runtime.read().state;
  expect(await runtime.execute(remove)).toMatchObject({status: "rejected", code: "pivotSourceInUse"}); expect(runtime.read().state).toBe(before);
  expect(await runtime.execute({kind: "workbook.batch", commands: [{kind: "pivot.delete", pivotIds: ["pivot-1"]}, remove]})).toMatchObject({status: "committed"});
  expect(runtime.read().state.document.pivotSources).toEqual({}); expect(runtime.read().state.document.tables).toEqual({});
  expect(runtime.read().state.document.pivotTables).toEqual({});
});

it("rejects unknown targets and late failures atomically, and handles empty/duplicate IDs", async () => {
  const runtime = await fixture(), before = runtime.read();
  expect(await runtime.execute({kind: "table.delete", tableIds: []})).toMatchObject({status: "unchanged"});
  expect(await runtime.execute({kind: "table.delete", tableIds: ["table-1", "missing"]})).toMatchObject({status: "rejected", code: "missingTable"});
  expect(await runtime.execute({kind: "workbook.batch", commands: [remove, {kind: "table.rename", tableId: "table-1", name: "Gone"}]})).toMatchObject({status: "rejected"});
  expect(runtime.read()).toBe(before);
  expect(prepareWorkbookCommand(before, remove, createFormulaEnvironment([aggregates]), resolveCalculationLimits({maxCellReads: 1}))).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.read()).toBe(before);
  expect(await runtime.execute({kind: "table.delete", tableIds: ["table-1", "table-1"]})).toMatchObject({status: "committed"});
});

it("releases table occupancy so previously blocked arrays can spill", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({...create, start: {row: 0, col: 1}, end: {row: 3, col: 1}});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "={1,2}"}]});
  expect(value(runtime, 1, 0)).toMatchObject({value: {value: {kind: "error", type: "#SPILL!"}}});
  expect(await runtime.execute(remove)).toMatchObject({status: "committed"});
  expect(value(runtime, 1, 1)).toMatchObject({value: {value: {kind: "number", value: 2}, spill: {kind: "child"}}});
});

it("severs table-backed chart sources without deleting the chart or literal title", async () => {
  const runtime = await fixture(), base = runtime.read();
  const state = ownData({...base.state, document: {...base.state.document, sheetObjects: {chart: {
    id: "chart", name: "Chart", kind: "chart" as const, sheetId: "sheet-1", zIndex: 0,
    anchor: {cell: {row: 5, col: 0}, offsetX: 0, offsetY: 0, width: 100, height: 100},
    chart: {title: "Sales", source: {kind: "table" as const, tableId: "table-1", orientation: "columns" as const}},
  }}}});
  const result = prepareWorkbookCommand({...base, state}, remove, createFormulaEnvironment([aggregates]));
  expect(result.status).toBe("prepared"); if (result.status !== "prepared") return;
  expect(result.state.document.sheetObjects.chart.chart).toEqual({title: "Sales"});
  expect(state.document.sheetObjects.chart.chart.source).toBeDefined();
});
