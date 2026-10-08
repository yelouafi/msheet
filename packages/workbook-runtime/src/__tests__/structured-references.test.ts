import { expect, it } from "vitest";
import type { SpreadsheetTable } from "@msheet/core/types";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { createFormulaEnvironment } from "../formula-environment";
import { prepareCalculatedState } from "../prepare-calculated-state";
import { prepareWorkbookCommand } from "../prepare-command";
import { ownData, type Immutable } from "../internal/owned-data";
import { readStoredCell } from "../internal/cell-store";
import type { CalculatedCell, WorkbookState } from "../model/workbook";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const table: SpreadsheetTable = {id: "table", name: "Sales", sheetId: "sheet-1", hasHeaders: true,
  range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, columns: [{id: "amount", name: "Amount", index: 0}]};
const registry = createFormulaEnvironment([aggregates]);
const limits = resolveCalculationLimits();
const value = (state: Immutable<WorkbookState>, row: number, col: number) => readStoredCell<CalculatedCell>(state.calculation.cells["sheet-1"], row, col);
function derive(state: Immutable<WorkbookState>) {
  const result = prepareCalculatedState(state, {}, registry, limits, new Date(0), createCalculationBudget(limits), true, {includeVolatile: false});
  if (result.status !== "prepared") throw new Error(`Unexpected preparation: ${result.status}`);
  return ownData(result.state);
}

it("recovers unresolved table references and invalidates shape changes without recalculating unrelated formulas", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"}, {row: 3, col: 0, input: "11"},
    {row: 0, col: 3, input: "=SUM(sales[amount])"}, {row: 1, col: 3, input: "=D1*2"}, {row: 2, col: 3, input: "=1+2"},
  ]});
  const missing = runtime.read().state;
  expect(value(missing, 0, 3)).toMatchObject({value: {value: {kind: "error", type: "#REF!"}}});
  const recovered = derive(ownData({...missing, document: {...missing.document, tables: {table}}}));
  expect(value(recovered, 0, 3)).toMatchObject({value: {value: {kind: "number", value: 10}}});
  expect(value(recovered, 1, 3)).toMatchObject({value: {value: {kind: "number", value: 20}}});
  const untouched = value(recovered, 2, 3), old = value(missing, 2, 3);
  if (untouched.present && old.present) expect(untouched.value).toBe(old.value);
  const expanded = derive(ownData({...recovered, document: {...recovered.document, tables: {table: {...table, range: {...table.range, end: {row: 3, col: 0}}}}}}));
  expect(value(expanded, 0, 3)).toMatchObject({value: {value: {kind: "number", value: 21}}});
  expect(value(expanded, 1, 3)).toMatchObject({value: {value: {kind: "number", value: 42}}});
  const removed = derive(ownData({...expanded, document: {...expanded.document, tables: {}}}));
  expect(value(removed, 0, 3)).toMatchObject({value: {value: {kind: "error", type: "#REF!"}}});
});

it("tracks structured reads through names and implicit current-row references", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"},
  ]});
  const initial = runtime.read().state;
  const state = ownData({...initial, document: {...initial.document, tables: {table: {...table,
    range: {...table.range, end: {row: 2, col: 1}}, columns: [...table.columns, {id: "double", name: "Double", index: 1}]}},
    namedRanges: {TOTAL: {name: "Total", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 0, col: 0}, refersTo: "=SUM(Sales[Amount])"}},
  }});
  const written = prepareWorkbookCommand({revision: 0, state}, {kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 1, col: 1, input: "=[@Amount]*2"}, {row: 0, col: 3, input: "=Total"},
  ]}, registry);
  if (written.status !== "prepared") throw new Error("Expected written formulas");
  const calculated = ownData(written.state);
  expect(value(calculated, 1, 1)).toMatchObject({value: {value: {kind: "number", value: 6}}});
  expect(value(calculated, 0, 3)).toMatchObject({value: {value: {kind: "number", value: 10}}});
  const updated = prepareWorkbookCommand({revision: 1, state: calculated}, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "13"}]}, registry);
  if (updated.status !== "prepared") throw new Error("Expected updated source");
  expect(value(ownData(updated.state), 1, 1)).toMatchObject({value: {value: {kind: "number", value: 26}}});
  expect(value(ownData(updated.state), 0, 3)).toMatchObject({value: {value: {kind: "number", value: 20}}});
});

it("orders long structured-reference chains without consuming dynamic recursion depth", async () => {
  const runtime = new WorkbookRuntime({rows: 1000, cols: 5}, () => {});
  const initial = runtime.read().state, tables: Record<string, SpreadsheetTable> = {};
  const writes = [];
  for (let index = 0; index < 180; index++) {
    const row = index * 3;
    tables[`t${index}`] = {id: `t${index}`, name: `Table${index}`, sheetId: "sheet-1", hasHeaders: true,
      range: {start: {row, col: 0}, end: {row: row + 1, col: 0}}, columns: [{id: "amount", name: "Amount", index: 0}]};
    writes.push({row: row + 1, col: 0, input: index === 179 ? "1" : `=Table${index + 1}[Amount]+1`});
  }
  const state = ownData({...initial, document: {...initial.document, tables}});
  const result = prepareWorkbookCommand({revision: 0, state}, {kind: "cells.write", sheetId: "sheet-1", writes}, registry, resolveCalculationLimits({maxDynamicDepth: 8}));
  expect(result.status).toBe("prepared");
  if (result.status === "prepared") expect(value(ownData(result.state), 1, 0)).toMatchObject({value: {value: {kind: "number", value: 180}}});
});
