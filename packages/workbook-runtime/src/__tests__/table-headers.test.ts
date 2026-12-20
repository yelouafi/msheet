import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";
import { prepareWorkbookCommand } from "../prepare-command";
import { createFormulaEnvironment } from "../formula-environment";
import { resolveCalculationLimits } from "../model/calculation-limits";

const write = (writes: {row: number; col: number; input: string}[]) => ({kind: "cells.write" as const, sheetId: "sheet-1", writes});
async function fixture() {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    write([{row: 0, col: 0, input: "Amount"}, {row: 0, col: 1, input: "Qty"}, {row: 0, col: 2, input: "Double"},
      {row: 1, col: 0, input: "10"}, {row: 1, col: 1, input: "2"}, {row: 1, col: 2, input: "=[@Amount]*2"},
      {row: 0, col: 5, input: "=SUM(Sales[Amount])"}, {row: 1, col: 5, input: "=SUM(Sales[Qty])"}]),
    {kind: "table.create", sheetId: "sheet-1", name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 2}},
    {kind: "name.setFormula", name: "Revenue", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=SUM(Sales[Amount])"},
    write([{row: 2, col: 5, input: "=Revenue*3"}]),
  ]})).toMatchObject({status: "committed"});
  return runtime;
}
const value = (runtime: WorkbookRuntime, row: number, col: number) => readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells["sheet-1"], row, col);

it("swaps header names atomically without swapping reference identity and restores exact history", async () => {
  const runtime = await fixture(), before = runtime.read().state;
  const observed: unknown[] = []; const unsubscribe = runtime.subscribe(() => observed.push(value(runtime, 0, 5)));
  const result = await runtime.execute(write([{row: 0, col: 0, input: "Qty"}, {row: 0, col: 1, input: "Amount"}]));
  expect(result.status).toBe("committed"); if (result.status !== "committed") return;
  const after = runtime.read().state;
  expect(after.document.tables["table-1"].columns.map(column => [column.id, column.name])).toEqual([["column_1", "Qty"], ["column_2", "Amount"], ["column_3", "Double"]]);
  expect(observed).toMatchObject([{value: {value: {kind: "number", value: 10}}}]);
  expect(value(runtime, 1, 5)).toMatchObject({value: {value: {kind: "number", value: 2}}});
  expect(value(runtime, 1, 2)).toMatchObject({value: {value: {kind: "number", value: 20}}});
  expect(value(runtime, 2, 5)).toMatchObject({value: {value: {kind: "number", value: 30}}});
  expect(readStoredCell<AuthoredCell>(after.document.sheets["sheet-1"].cells, 1, 2)).toMatchObject({value: {content: {formula: "=[@Qty]*2"}}});
  unsubscribe();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});

it("uses final duplicate writes and normalizes blank/duplicate headers without cascading renames", async () => {
  const runtime = await fixture();
  expect(await runtime.execute(write([{row: 0, col: 0, input: "Temporary"}, {row: 0, col: 0, input: "Qty"}, {row: 0, col: 2, input: ""}]))).toMatchObject({status: "committed"});
  expect(runtime.read().state.document.tables["table-1"].columns.map(column => column.name)).toEqual(["Qty", "Qty2", "Column3"]);
  expect(value(runtime, 0, 5)).toMatchObject({value: {value: {kind: "number", value: 10}}});
  expect(value(runtime, 1, 5)).toMatchObject({value: {value: {kind: "number", value: 2}}});
});

it("rewrites newly submitted formulas once and limits implicit references to their table", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", name: "Other", start: {row: 5, col: 0}, end: {row: 7, col: 1}});
  await runtime.execute(write([{row: 6, col: 1, input: "=[@Amount]"}]));
  expect(await runtime.execute(write([{row: 0, col: 0, input: "Revenue"}, {row: 2, col: 2, input: "=[@Amount]*4"}, {row: 3, col: 5, input: "=SUM(Sales[Amount])"}]))).toMatchObject({status: "committed"});
  const cells = runtime.read().state.document.sheets["sheet-1"].cells;
  expect(readStoredCell<AuthoredCell>(cells, 2, 2)).toMatchObject({value: {content: {formula: "=[@Revenue]*4"}}});
  expect(readStoredCell<AuthoredCell>(cells, 6, 1)).toMatchObject({value: {content: {formula: "=[@Amount]"}}});
  expect(value(runtime, 3, 5)).toMatchObject({value: {value: {kind: "number", value: 10}}});
});

it("rolls back header metadata and formulas on late batch or resource failure", async () => {
  const runtime = await fixture(), before = runtime.read();
  const edit = write([{row: 0, col: 0, input: "Revenue"}]);
  expect(await runtime.execute({kind: "workbook.batch", commands: [edit, {kind: "table.rename", tableId: "table-1", name: "A1"}]})).toMatchObject({status: "rejected"});
  expect(runtime.read()).toBe(before);
  expect(prepareWorkbookCommand(before, edit, createFormulaEnvironment([aggregates]), resolveCalculationLimits({maxCellReads: 3}))).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.read()).toBe(before);
});

it("refreshes automatic Pivot field labels while retaining column IDs and manual snapshots", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "sheet.create", name: "Reports"});
  for (const [index, policy] of (["manual", "onSourceChange"] as const).entries()) {
    expect(await runtime.execute({kind: "pivot.create", name: `Report${index}`, sheetId: "sheet-2", anchor: {row: index * 5, col: 0},
      source: {kind: "table", tableId: "table-1", refreshPolicy: policy},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "column_1", caption: "Sum", summarizeBy: "sum"}]},
    })).toMatchObject({status: "committed"});
  }
  const before = runtime.read().state;
  let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute(write([{row: 0, col: 0, input: "Revenue"}]))).toMatchObject({status: "committed"});
  expect(publications).toBe(1);
  const after = runtime.read().state;
  expect(after.calculation.pivots["pivot-1"]).toBe(before.calculation.pivots["pivot-1"]);
  expect(after.calculation.pivots["pivot-2"]).toMatchObject({resultRevision: 2, sourceRevision: 2,
    sourceSnapshot: {fields: [{id: "column_1", name: "Revenue"}, {id: "column_2", name: "Qty"}, {id: "column_3", name: "Double"}]}});
  expect(after.document.pivotTables["pivot-2"].definition.measures[0].sourceFieldId).toBe("column_1");
});

it("preserves calculated references through successive special-character header renames", async () => {
  const runtime = await fixture();
  for (const [input, name] of [["[Net]", "[Net]"], ["#Totals", "#Totals"], ["@Revenue", "@Revenue"],
    ["Owner's", "Owner's"], ["''[]#@", "'[]#@"], ["Amount", "Amount"]]) {
    expect(await runtime.execute(write([{row: 0, col: 0, input}]))).toMatchObject({status: "committed"});
    expect(runtime.read().state.document.tables["table-1"].columns[0].name).toBe(name);
    expect(value(runtime, 0, 5)).toMatchObject({value: {value: {kind: "number", value: 10}}});
    expect(value(runtime, 1, 2)).toMatchObject({value: {value: {kind: "number", value: 20}}});
    expect(value(runtime, 2, 5)).toMatchObject({value: {value: {kind: "number", value: 30}}});
  }
});

it("names a header typed with a leading apostrophe by its text value without rewriting the cell", async () => {
  const runtime = await fixture();
  expect(await runtime.execute(write([{row: 0, col: 0, input: "'[]#@"}]))).toMatchObject({status: "committed"});
  const state = runtime.read().state;
  expect(state.document.tables["table-1"].columns[0].name).toBe("[]#@");
  expect(readStoredCell<AuthoredCell>(state.document.sheets["sheet-1"].cells, 0, 0))
    .toMatchObject({value: {content: {kind: "literal", input: "'[]#@", value: "[]#@", source: {kind: "text"}}}});
});

it("stores formula-like headers as literal labels and never rewrites their embedded text", async () => {
  const runtime = await fixture();
  const label = "=SUM(Sales[Qty])";
  expect(await runtime.execute(write([{row: 0, col: 0, input: label}]))).toMatchObject({status: "committed"});
  const first = runtime.read().state;
  expect(readStoredCell<AuthoredCell>(first.document.sheets["sheet-1"].cells, 0, 0)).toMatchObject({value: {content: {kind: "literal", input: label, value: label}}});
  expect(readStoredCell(first.calculation.programs["sheet-1"], 0, 0).present).toBe(false);
  expect(value(runtime, 0, 0)).toMatchObject({value: {value: label}});
  expect(value(runtime, 0, 5)).toMatchObject({value: {value: {kind: "number", value: 10}}});
  expect(await runtime.execute(write([{row: 0, col: 0, input: label}]))).toMatchObject({status: "unchanged"});
  expect(runtime.read().state).toBe(first);
  await runtime.execute(write([{row: 0, col: 1, input: "Count"}]));
  await runtime.execute({kind: "table.rename", tableId: "table-1", name: "Orders"});
  expect(runtime.read().state.document.tables["table-1"].columns[0].name).toBe(label);
  expect(value(runtime, 0, 0)).toMatchObject({value: {value: label}});
  expect(value(runtime, 0, 5)).toMatchObject({value: {value: {kind: "number", value: 10}}});
});

it("materializes normalized header labels and treats edits normalizing to current labels as unchanged", async () => {
  const runtime = await fixture();
  await runtime.execute(write([{row: 0, col: 0, input: "Qty"}, {row: 0, col: 2, input: ""}]));
  for (const [col, label] of ["Qty", "Qty2", "Column3"].entries()) {
    expect(value(runtime, 0, col)).toMatchObject({value: {value: label}});
    expect(runtime.read().state.document.tables["table-1"].columns[col].name).toBe(label);
  }
  const before = runtime.read().state;
  expect(await runtime.execute(write([{row: 0, col: 0, input: " Qty "}]))).toMatchObject({status: "unchanged"});
  expect(runtime.read().state).toBe(before);
});

it("converts existing formula/numeric/blank headers on creation while retaining exact undo state", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute(write([{row: 0, col: 0, input: "=1+2"}, {row: 0, col: 1, input: "123"}, {row: 0, col: 4, input: "=A1"}]));
  const before = runtime.read().state;
  const result = await runtime.execute({kind: "table.create", sheetId: "sheet-1", name: "Headers", start: {row: 0, col: 0}, end: {row: 2, col: 2}});
  expect(result.status).toBe("committed"); if (result.status !== "committed") return;
  for (const [col, label] of ["=1+2", "123", "Column3"].entries()) expect(value(runtime, 0, col)).toMatchObject({value: {value: label}});
  expect(value(runtime, 0, 4)).toMatchObject({value: {value: "=1+2"}});
  expect(readStoredCell(runtime.read().state.calculation.programs["sheet-1"], 0, 0).present).toBe(false);
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
});
