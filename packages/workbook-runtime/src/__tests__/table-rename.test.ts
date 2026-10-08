import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";
import type { WorkbookCommand } from "../commands";
import { prepareWorkbookCommand } from "../prepare-command";
import { createFormulaEnvironment } from "../formula-environment";
import { ownData } from "../internal/owned-data";
import { resolveCalculationLimits } from "../model/calculation-limits";

async function fixture() {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"},
      {row: 0, col: 3, input: "=SUM(sales[Amount])"}, {row: 1, col: 3, input: '=SUM(Sales[Amount])+SUM(Orders[Amount])'},
      {row: 2, col: 3, input: '="Sales[Amount]"'}, {row: 3, col: 3, input: "Sales[Amount]"}]},
    {kind: "table.create", sheetId: "sheet-1", name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 0}},
    {kind: "name.setFormula", name: "Revenue", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=SUM(Sales[Amount])"},
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 4, col: 3, input: "=Revenue*2"}]},
  ]})).toMatchObject({status: "committed"});
  return runtime;
}
const rename = {kind: "table.rename" as const, tableId: "table-1", name: "Orders"};
const value = (runtime: WorkbookRuntime, row: number) => readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells["sheet-1"], row, 3);

it("atomically renames explicit references, recovers unresolved targets, preserves text, and restores history", async () => {
  const runtime = await fixture(), before = runtime.read().state;
  const observed: unknown[] = [];
  const unsubscribe = runtime.subscribe(() => observed.push(value(runtime, 1)));
  const command = {...rename}; const pending = runtime.execute(command); command.name = "ChangedAfterSubmission";
  const result = await pending;
  expect(result.status).toBe("committed"); if (result.status !== "committed") return;
  const after = runtime.read().state;
  expect(after.document.tables["table-1"].name).toBe("Orders");
  expect(after.identities).toBe(before.identities);
  expect(value(runtime, 0)).toMatchObject({value: {value: {kind: "number", value: 10}}});
  expect(observed).toMatchObject([{value: {value: {kind: "number", value: 20}}}]);
  expect(value(runtime, 4)).toMatchObject({value: {value: {kind: "number", value: 20}}});
  expect(value(runtime, 2)).toMatchObject({value: {value: "Sales[Amount]"}});
  expect(readStoredCell<AuthoredCell>(after.document.sheets["sheet-1"].cells, 3, 3)).toMatchObject({value: {content: {input: "Sales[Amount]"}}});
  expect(Object.values(after.document.namedRanges)[0].refersTo).toBe("=SUM(Orders[Amount])");
  expect(before.document.tables["table-1"].name).toBe("Sales");
  unsubscribe();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});

it("rejects invalid/conflicting names and late batch or resource failures without partial rewriting", async () => {
  const runtime = await fixture(), before = runtime.read();
  for (const command of [{...rename, name: "Revenue"}, {...rename, name: " "}, {...rename, name: "A1"}, {...rename, tableId: "missing"}, {...rename, name: null}]) {
    expect(await runtime.execute(command as unknown as WorkbookCommand)).toMatchObject({status: "rejected"});
    expect(runtime.read()).toBe(before);
  }
  expect(await runtime.execute({...rename, name: " Sales "})).toMatchObject({status: "unchanged"});
  expect(await runtime.execute({kind: "workbook.batch", commands: [rename, {...rename, name: "Revenue"}]})).toMatchObject({status: "rejected"});
  expect(runtime.read()).toBe(before);
  const rejected = prepareWorkbookCommand(before, rename, createFormulaEnvironment([aggregates]), resolveCalculationLimits({maxCellReads: 1}));
  expect(rejected).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.read()).toBe(before);
});

it("rewrites validation, conditional formatting and every table's stored formulas", async () => {
  const runtime = await fixture(), base = runtime.read(), sheet = base.state.document.sheets["sheet-1"], table = base.state.document.tables["table-1"];
  const state = ownData({...base.state, document: {...base.state.document, sheets: {...base.state.document.sheets, "sheet-1": {...sheet,
    dataValidationRules: [{id: "validate", ranges: [], condition: {kind: "customFormula" as const, formula: "=SUM(Sales[Amount])>0", formulaAnchor: {row: 0, col: 0}}, allowBlank: true, invalidBehavior: "reject" as const}],
    conditionalFormats: [{id: "condition", ranges: [], priority: 0, format: {}, condition: {type: "formula" as const, formula: "=SUM(Sales[Amount])>0"}}],
  }}, tables: {...base.state.document.tables, other: {...table, id: "other", name: "Other", range: {start: {row: 10, col: 0}, end: {row: 12, col: 0}},
    columns: [{...table.columns[0], calculatedFormula: "=SUM(Sales[Amount])", total: {function: "none" as const, customFormula: "=SUM(Sales[Amount])"}}]}}}});
  const result = prepareWorkbookCommand({...base, state}, rename, createFormulaEnvironment([aggregates]));
  expect(result.status).toBe("prepared"); if (result.status !== "prepared") return;
  expect(result.state.document.sheets["sheet-1"].dataValidationRules?.[0].condition).toMatchObject({formula: "=SUM(Orders[Amount])>0"});
  expect(result.state.document.sheets["sheet-1"].conditionalFormats?.[0].condition).toMatchObject({formula: "=SUM(Orders[Amount])>0"});
  expect(result.state.document.tables.other.columns[0]).toMatchObject({calculatedFormula: "=SUM(Orders[Amount])", total: {customFormula: "=SUM(Orders[Amount])"}});
  expect(state.document.tables.other.columns[0].calculatedFormula).toBe("=SUM(Sales[Amount])");
});

it("supports case-only and sequential batch renames", async () => {
  const runtime = await fixture();
  expect(await runtime.execute({...rename, name: "sALES"})).toMatchObject({status: "committed"});
  expect(runtime.read().state.document.tables["table-1"].name).toBe("sALES");
  expect(await runtime.execute({kind: "workbook.batch", commands: [rename, {...rename, name: "FinalSales"}]})).toMatchObject({status: "committed"});
  expect(runtime.read().state.document.tables["table-1"].name).toBe("FinalSales");
  expect(value(runtime, 1)).toMatchObject({value: {value: {kind: "number", value: 20}}});
});

it("preserves table-backed Pivot identities and manual captures across renames", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "sheet.create", name: "Reports"});
  for (const [index, policy] of (["manual", "onSourceChange"] as const).entries()) {
    expect(await runtime.execute({kind: "pivot.create", name: `Report${index}`, sheetId: "sheet-2", anchor: {row: index * 5, col: 0},
      source: {kind: "table", tableId: "table-1", refreshPolicy: policy},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "column_1", caption: "Sum", summarizeBy: "sum"}]},
    })).toMatchObject({status: "committed"});
  }
  const before = runtime.read().state;
  expect(await runtime.execute(rename)).toMatchObject({status: "committed"});
  const after = runtime.read().state;
  expect(after.document.pivotTables).toBe(before.document.pivotTables);
  expect(after.calculation.pivots["pivot-1"]).toBe(before.calculation.pivots["pivot-1"]);
  for (const source of Object.values(after.document.pivotSources)) expect(source).toMatchObject({kind: "table", tableId: "table-1"});
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "11"}]})).toMatchObject({status: "committed"});
  expect(runtime.read().state.calculation.pivots["pivot-1"]).toBe(before.calculation.pivots["pivot-1"]);
  expect(runtime.read().state.calculation.pivots["pivot-2"].sourceSnapshot.records).toMatchObject([
    {column_1: {kind: "number", value: 11}}, {column_1: {kind: "number", value: 7}},
  ]);
});
