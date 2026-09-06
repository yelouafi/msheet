import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { createFormulaEnvironment } from "../formula-environment";
import { prepareWorkbookCommand } from "../prepare-command";
import { ownData } from "../internal/owned-data";
import { exportWorkbookDocument } from "../export-workbook-document";
import { loadWorkbookRuntime } from "../index";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { readStoredCell } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";
const sheetId = "sheet-1", registry = createFormulaEnvironment([aggregates]);
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "3"}, {row: 1, col: 0, input: "7"}, {row: 2, col: 0, input: "11"},
    {row: 0, col: 2, input: "=SUBTOTAL(109,A1:A3)"}, {row: 1, col: 2, input: "=SUBTOTAL(9,A1:A3)"},
  ]});
  return runtime.read();
}
const value = (state: Parameters<typeof exportWorkbookDocument>[0], row: number) => readStoredCell<CalculatedCell>(state.calculation.cells[sheetId], row, 2);

it("excludes collapsed outline rows from hidden-aware aggregates while keeping ordinary SUBTOTAL semantics", async () => {
  const base = await fixture();
  const state = ownData({...base.state, document: {...base.state.document, sheets: {...base.state.document.sheets,
    [sheetId]: {...base.state.document.sheets[sheetId], rowGroups: [{id: "outer", start: 0, end: 1, collapsed: true}]}}}});
  const result = prepareWorkbookCommand({...base, state}, {kind: "workbook.recalculate", mode: "all"}, registry);
  if (result.status !== "prepared") throw new Error(`Unexpected ${result.status}`);
  const settled = ownData(result.state);
  expect(value(settled, 0)).toMatchObject({value: {value: {kind: "number", value: 11}}});
  expect(value(settled, 1)).toMatchObject({value: {value: {kind: "number", value: 21}}});
  const loaded = loadWorkbookRuntime(exportWorkbookDocument(settled, createCalculationBudget(resolveCalculationLimits())), {formulaFunctionPacks: [aggregates]}, () => {});
  expect(loaded.status).toBe("loaded");
});

it("combines manual hiding with nested collapse and restores values when both are removed", async () => {
  const base = await fixture();
  const state = ownData({...base.state, document: {...base.state.document, sheets: {...base.state.document.sheets,
    [sheetId]: {...base.state.document.sheets[sheetId], hiddenRows: {2: true}, rowGroups: [
      {id: "outer", start: 0, end: 1, collapsed: false}, {id: "inner", start: 1, end: 1, collapsed: true},
    ]}}}});
  const result = prepareWorkbookCommand({...base, state}, {kind: "workbook.recalculate", mode: "all"}, registry);
  if (result.status !== "prepared") throw new Error(`Unexpected ${result.status}`);
  expect(value(ownData(result.state), 0)).toMatchObject({value: {value: {kind: "number", value: 3}}});
  const restored = prepareWorkbookCommand(base, {kind: "workbook.recalculate", mode: "all"}, registry);
  if (restored.status !== "prepared") throw new Error(`Unexpected ${restored.status}`);
  expect(value(ownData(restored.state), 0)).toMatchObject({value: {value: {kind: "number", value: 21}}});
});
