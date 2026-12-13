import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";
import type { WorkbookCommand } from "../commands";

const hide = {kind: "sheet.setAxisVisibility" as const, sheetId: "sheet-1", axis: "row" as const, writes: [{index: 1, hidden: true}]};
async function fixture() {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 1, col: 0, input: "5"}, {row: 2, col: 0, input: "9"}, {row: 0, col: 3, input: "=SUBTOTAL(9,A2:A3)"},
    {row: 0, col: 4, input: "=SUBTOTAL(109,A2:A3)"}, {row: 0, col: 5, input: "=AGGREGATE(9,5,A2:A3)"}, {row: 0, col: 6, input: "=E1*2"},
  ]});
  return runtime;
}
const value = (runtime: WorkbookRuntime, col: number) => readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells["sheet-1"], 0, col);

it("owns hidden-row writes and publishes recalculated aggregates with exact history", async () => {
  const runtime = await fixture(), before = runtime.read().state;
  const observed: unknown[] = []; const unsubscribe = runtime.subscribe(() => observed.push(value(runtime, 4)));
  const command = {...hide, writes: [{index: 1, hidden: true}]};
  const pending = runtime.execute(command); command.writes[0].index = 2;
  const result = await pending;
  expect(result.status).toBe("committed"); if (result.status !== "committed") return;
  const after = runtime.read().state;
  expect(after.document.sheets["sheet-1"].hiddenRows).toEqual({1: true});
  expect(value(runtime, 3)).toMatchObject({value: {value: {kind: "number", value: 14}}});
  expect(observed).toMatchObject([{value: {value: {kind: "number", value: 9}}}]);
  expect(value(runtime, 5)).toMatchObject({value: {value: {kind: "number", value: 9}}});
  expect(value(runtime, 6)).toMatchObject({value: {value: {kind: "number", value: 18}}});
  unsubscribe();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  await runtime.execute({...hide, writes: [{index: 1, hidden: false}]});
  expect(runtime.read().state.document.sheets["sheet-1"].hiddenRows).toEqual({});
  expect(value(runtime, 4)).toMatchObject({value: {value: {kind: "number", value: 14}}});
});

it("filter applications clear body manual visibility and preserve column visibility", async () => {
  const runtime = await fixture();
  await runtime.execute(hide);
  const calculation = runtime.read().state.calculation;
  await runtime.execute({...hide, axis: "column", writes: [{index: 0, hidden: true}]});
  expect(runtime.read().state.calculation).toBe(calculation);
  await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, criteria: {0: {type: "lessThan", value: 8}}});
  expect(value(runtime, 3)).toMatchObject({value: {value: {kind: "number", value: 5}}});
  expect(value(runtime, 4)).toMatchObject({value: {value: {kind: "number", value: 5}}});
  await runtime.execute({kind: "filter.remove", target: {kind: "range", sheetId: "sheet-1"}});
  expect(runtime.read().state.document.sheets["sheet-1"].hiddenRows).toEqual({});
  expect(value(runtime, 4)).toMatchObject({value: {value: {kind: "number", value: 14}}});
});

it("rejects invalid and over-budget writes and treats net-zero writes as unchanged", async () => {
  const runtime = await fixture(), before = runtime.read().state;
  expect(await runtime.execute({...hide, writes: [{index: 1, hidden: true}, {index: 1, hidden: false}]})).toMatchObject({status: "unchanged"});
  for (const writes of [[{index: -1, hidden: true}], [{index: 0.5, hidden: false}], [{index: 0, hidden: "yes"}]]) {
    expect(await runtime.execute({...hide, writes} as unknown as WorkbookCommand)).toMatchObject({status: "rejected", code: "invalidAxisVisibility"});
    expect(runtime.read().state).toBe(before);
  }
  expect(await runtime.execute({kind: "workbook.batch", commands: [hide, {...hide, sheetId: "missing"}]})).toMatchObject({status: "rejected"});
  expect(runtime.read().state).toBe(before);
  const limited = new WorkbookRuntime({calculationLimits: {maxMaterializedCells: 1}}, () => {}), initial = limited.read().state;
  expect(await limited.execute({...hide, writes: [{index: 1, hidden: true}, {index: 2, hidden: true}]})).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(limited.read().state).toBe(initial);
});
