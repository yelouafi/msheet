import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {prepareAuthoredWorkbookChanges} from "../prepare-authored-cell-changes";
import {CellEditor, readStoredCell} from "../internal/cell-store";
import type {AuthoredCell} from "../model/workbook";
import {createFormulaEnvironment} from "../formula-environment";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
async function fixture() {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  await runtime.execute({kind: "sheet.create", name: "Totals"});
  for (const [sheetId, name, header, value] of [["sheet-1", "Sales", "Amount", "10"], ["sheet-2", "Units", "Qty", "7"]]) {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: header}, {row: 1, col: 0, input: value}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, name, start: {row: 0, col: 0}, end: {row: 1, col: 0}})).status).toBe("committed");
  }
  return runtime;
}
it("normalizes multiple sheets before rewriting newly installed formulas and calculating", async () => {
  const runtime = await fixture(), state = runtime.read().state;
  const prepared: Parameters<typeof prepareAuthoredWorkbookChanges>[1] = Object.fromEntries([
    ["sheet-1", "Revenue"], ["sheet-2", "Count"], ["sheet-3", "=SUM(Sales[Amount])+SUM(Units[Qty])"],
  ].map(([id, input]) => {
    const editor = new CellEditor<AuthoredCell>(state.document.sheets[id].cells);
    editor.set(0, 0, {content: input.startsWith("=") ? {kind: "formula", formula: input}
      : {kind: "literal", input, value: input, source: {kind: "text"}}});
    return [id, {...editor.finish(), requiredRows: 10, requiredCols: 10}];
  }));
  const result = prepareAuthoredWorkbookChanges(state, prepared, createFormulaEnvironment([aggregates]), resolveCalculationLimits(), new Date(0), budget());
  expect(result.status).toBe("prepared");
  if (result.status !== "prepared") throw new Error(JSON.stringify(result));
  expect(result.state.document.tables["table-1"].columns[0].name).toBe("Revenue");
  expect(result.state.document.tables["table-2"].columns[0].name).toBe("Count");
  expect(readStoredCell(result.state.document.sheets["sheet-3"].cells, 0, 0)).toMatchObject({value: {content: {formula: "=SUM(Sales[Revenue])+SUM(Units[Count])"}}});
  expect(readStoredCell(result.state.calculation.cells["sheet-3"], 0, 0)).toMatchObject({value: {value: {kind: "number", value: 17}}});
  expect(runtime.read().state).toBe(state);
  expect(prepareAuthoredWorkbookChanges(state, prepared, createFormulaEnvironment([aggregates]), resolveCalculationLimits(), new Date(0),
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})))).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.read().state).toBe(state);
});
