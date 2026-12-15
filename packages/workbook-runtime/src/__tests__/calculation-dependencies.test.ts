import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";
import type { CalculationDependencies } from "../model/calculation-dependencies";
import { FORMULA_FUNCTION_PACK as reference } from "@msheet/formula-pack-reference";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { FORMULA_FUNCTION_PACK as information } from "@msheet/formula-pack-information";

function dependencies(runtime: WorkbookRuntime, col = 0) {
  const cell = readStoredCell<CalculationDependencies>(runtime.read().state.calculation.dependencies["sheet-1"], 0, col);
  if (!cell.present) throw Error("Expected dependencies");
  return cell.value;
}
const point = (row: number, col: number) => ({ sheet: "SHEET1", top: row, bottom: row, left: col, right: col });
const write = (runtime: WorkbookRuntime, writes: {row: number; col: number; input: string}[]) => runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes});

it("replaces dynamic reads on retargeting and restores the exact dependency version", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [reference]}, () => {});
  await write(runtime, [{row: 0, col: 0, input: "=INDIRECT(B1)"}, {row: 0, col: 1, input: "C1"},
    {row: 0, col: 2, input: "3"}, {row: 0, col: 3, input: "7"}]);
  expect(dependencies(runtime).values).toEqual(expect.arrayContaining([point(0, 1), point(0, 2)]));
  const before = runtime.read();
  const result = await write(runtime, [{row: 0, col: 1, input: "D1"}]);
  expect(dependencies(runtime).values).toEqual(expect.arrayContaining([point(0, 1), point(0, 3)]));
  expect(dependencies(runtime).values).not.toContainEqual(point(0, 2));
  if (result.status !== "committed") throw Error("Expected commit");
  await runtime.restore(result.commit.history, "undo");
  expect(runtime.read().state).toBe(before.state);
  expect(dependencies(runtime).values).toContainEqual(point(0, 2));
});

it("attributes nested formula reads to their own formula", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [reference]}, () => {});
  await write(runtime, [{row: 0, col: 0, input: '=INDIRECT("B1")'}, {row: 0, col: 1, input: "=C1+1"}, {row: 0, col: 2, input: "4"}]);
  expect(dependencies(runtime).values).toEqual([point(0, 1)]);
  expect(dependencies(runtime, 1).values).toEqual([point(0, 2)]);
});

it("records a range as one region and input reads separately", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates, information, reference]}, () => {});
  await write(runtime, [{row: 0, col: 0, input: "=SUM(A2:A100)"}, {row: 0, col: 1, input: "=FORMULATEXT(A1)"}]);
  expect(dependencies(runtime).values).toEqual([{sheet: "SHEET1", top: 1, left: 0, bottom: 99, right: 0}]);
  expect(dependencies(runtime, 1).inputs).toEqual([point(0, 0)]);
});

it("records unresolved names and preserves reads proving a spill cycle", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await write(runtime, [{row: 0, col: 0, input: "=UnknownName"}, {row: 0, col: 2, input: "={1,1}+D1"}]);
  expect(dependencies(runtime).names).toEqual([{name: "UNKNOWNNAME", qualifier: null, sheetId: "sheet-1"}]);
  expect(dependencies(runtime, 2).values).toContainEqual(point(0, 3));
  await write(runtime, [{row: 0, col: 0, input: "5"}]);
  expect(readStoredCell(runtime.read().state.calculation.dependencies["sheet-1"], 0, 0).present).toBe(false);
});

it("records invoked function volatility without exposing mutable registry state", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [{functions: [{id: "tick", canonicalName: "TICK", category: "test", volatile: true,
    impl: () => ({kind: "number", value: 1})}]}]}, () => {});
  await write(runtime, [{row: 0, col: 0, input: "=TICK()"}]);
  expect(dependencies(runtime).functions).toEqual([{id: "tick", volatile: true}]);
  expect(Object.isFrozen(dependencies(runtime).functions)).toBe(true);
});

it("evaluates a volatile aggregate argument once per recalculation and retains its cell dependency", async () => {
  let calls = 0;
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates, {functions: [
    {id: "tick", canonicalName: "TICK", category: "test", volatile: true,
      impl: () => ({kind: "number", value: ++calls})},
  ]}]}, () => {});
  try {
    await write(runtime, [{row: 0, col: 0, input: "3"}, {row: 0, col: 1, input: "=SUM(TICK()+A1)"}]);
    expect(calls).toBe(1);
    const first = readStoredCell(runtime.read().state.calculation.cells["sheet-1"], 0, 1);
    expect(first.present && first.value.value).toEqual({kind: "number", value: 4});
    expect(dependencies(runtime, 1).values).toEqual([point(0, 0)]);
    expect(dependencies(runtime, 1).functions).toContainEqual({id: "tick", volatile: true});

    await write(runtime, [{row: 0, col: 0, input: "4"}]);
    expect(calls).toBe(2);
    const second = readStoredCell(runtime.read().state.calculation.cells["sheet-1"], 0, 1);
    expect(second.present && second.value.value).toEqual({kind: "number", value: 6});
    expect(dependencies(runtime, 1).values).toEqual([point(0, 0)]);
  } finally {runtime.dispose();}
});
