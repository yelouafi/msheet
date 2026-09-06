import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";
import type { WorkbookCommand } from "../commands";

const target = {kind: "range" as const, sheetId: "sheet-1"};
const range = {start: {row: 0, col: 0}, end: {row: 3, col: 0}};
async function fixture() {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "5"}, {row: 2, col: 0, input: "9"},
    {row: 0, col: 3, input: "=SUBTOTAL(9,A2:A4)"},
  ]});
  return runtime;
}
const subtotal = (runtime: WorkbookRuntime) => readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells["sheet-1"], 0, 3);

it("owns criteria and publishes visibility/subtotals together with exact undo and redo", async () => {
  const runtime = await fixture(), before = runtime.read().state;
  const observed: unknown[] = []; const unsubscribe = runtime.subscribe(() => observed.push(subtotal(runtime)));
  const criteria = {0: {type: "oneOf" as const, values: [9]}};
  const pending = runtime.execute({kind: "filter.set", target, range, criteria}); criteria[0].values[0] = 5;
  const result = await pending;
  expect(result.status).toBe("committed"); if (result.status !== "committed") return;
  const after = runtime.read().state;
  expect(after.calculation.filteredRows["sheet-1"]).toEqual({1: true, 3: true});
  expect(observed).toMatchObject([{value: {value: {kind: "number", value: 9}}}]);
  expect(after.document.sheets["sheet-1"].filters?.default.criteria[0]).toEqual({type: "oneOf", values: [9]});
  unsubscribe();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  expect(await runtime.execute({kind: "filter.remove", target})).toMatchObject({status: "committed"});
  expect(runtime.read().state.calculation.filteredRows["sheet-1"]).toEqual({});
  expect(subtotal(runtime)).toMatchObject({value: {value: {kind: "number", value: 14}}});
});

it("supports table criteria, replacement criteria and unchanged normalized definitions", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", ...range});
  const tableTarget = {kind: "table" as const, sheetId: "sheet-1", tableId: "table-1"};
  expect(await runtime.execute({kind: "filter.set", target: tableTarget, criteria: {0: {type: "compound", operator: "and", criteria: [{type: "greaterThan", value: 6}, {type: "lessThan", value: 10}]}}})).toMatchObject({status: "committed"});
  expect(subtotal(runtime)).toMatchObject({value: {value: {kind: "number", value: 9}}});
  const set = {kind: "filter.set" as const, target: tableTarget, criteria: {0: {type: "equals" as const, value: 5}}};
  await runtime.execute(set);
  const state = runtime.read().state;
  expect(subtotal(runtime)).toMatchObject({value: {value: {kind: "number", value: 5}}});
  expect(await runtime.execute(set)).toMatchObject({status: "unchanged"}); expect(runtime.read().state).toBe(state);
  await runtime.execute({kind: "filter.remove", target: tableTarget});
  expect(runtime.read().state.document.tables["table-1"].filter).toBeUndefined();
  expect(subtotal(runtime)).toMatchObject({value: {value: {kind: "number", value: 14}}});
});

it("rejects malformed criteria, invalid ranges and foreign targets without mutation", async () => {
  const runtime = await fixture(), before = runtime.read().state;
  const invalid = [
    {0: {type: "unknown"}}, {0: {type: "greaterThan", value: Infinity}}, {0: {type: "oneOf", values: [null]}},
    {0: {type: "color", target: "bgColor", color: "bad color"}}, {0: {type: "compound", operator: "and", criteria: [{type: "blank"}]}},
    {1: {type: "blank"}}, {"01": {type: "blank"}}, {0: {type: "dateBefore", value: "today"}},
  ];
  for (const criteria of invalid) {
    expect(await runtime.execute({kind: "filter.set", target, range, criteria} as unknown as WorkbookCommand), JSON.stringify(criteria)).toMatchObject({status: "rejected", code: "invalidFilter"});
    expect(runtime.read().state).toBe(before);
  }
  expect(await runtime.execute({kind: "filter.set", target, criteria: {}})).toMatchObject({status: "rejected"});
  expect(await runtime.execute({kind: "filter.set", target, range: {start: {row: -1, col: 0}, end: {row: 2, col: 0}}, criteria: {}})).toMatchObject({status: "rejected"});
  expect(await runtime.execute({kind: "filter.remove", target: {kind: "table", sheetId: "sheet-1", tableId: "missing"}})).toMatchObject({status: "rejected", code: "invalidFilterTarget"});
  expect(runtime.read().state).toBe(before);
});

it("rolls back nonsettling feedback and late batch failure through the public coordinator", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "=5-2*SUBTOTAL(9,A2:A2)"}]});
  const before = runtime.read().state;
  let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute({kind: "filter.set", target, range: {start: {row: 0, col: 1}, end: {row: 1, col: 1}}, criteria: {1: {type: "greaterThan", value: 0}}})).toMatchObject({status: "rejected", code: "filterCalculationDidNotSettle"});
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "filter.set", target, range, criteria: {0: {type: "equals", value: 9}}},
    {kind: "filter.set", target, criteria: {5: {type: "blank"}}},
  ]})).toMatchObject({status: "rejected"});
  expect(publications).toBe(0); expect(runtime.read().state).toBe(before);
  expect(await runtime.execute({kind: "filter.set", target, range, criteria: {0: {type: "equals", value: 9}}})).toMatchObject({status: "committed"});
  expect(publications).toBe(1);
});

it("bounds value-list preparation and evaluation without publishing partial criteria", async () => {
  for (const calculationLimits of [{maxMaterializedCells: 2}, {maxDependencyEdges: 2}]) {
    const runtime = new WorkbookRuntime({calculationLimits}, () => {}), before = runtime.read().state;
    expect(await runtime.execute({kind: "filter.set", target, range, criteria: {0: {type: "oneOf", values: [1, 2, 3]}}})).toMatchObject({status: "rejected", code: "calculationLimit"});
    expect(runtime.read().state).toBe(before);
  }
});
