import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell, storedCells } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";
import { FORMULA_FUNCTION_PACK as logical } from "@msheet/formula-pack-logical";
import { FORMULA_FUNCTION_PACK as reference } from "@msheet/formula-pack-reference";
import { prepareCalculation } from "../features/calculation";
import { createFormulaEnvironment } from "../formula-environment";
import { createCommandBudget, DEFAULT_CALCULATION_LIMITS } from "../model/calculation-limits";
const write = (runtime: WorkbookRuntime, row: number, col: number, input: string) => runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row, col, input}]});
function value(runtime: WorkbookRuntime, row = 0, col = 0) {
  const cell = readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells["sheet-1"], row, col);
  return cell.present ? cell.value.value : null;
}

it("skips unrelated deterministic functions and retains their calculated records", async () => {
  const calls: string[] = [];
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [{functions: [{
    id: "watch", canonicalName: "WATCH", category: "test",
    impl: (args, ctx, evaluate) => { calls.push(`${ctx.currentCell?.col}`); return evaluate(args[0], ctx); },
  }]}]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "=WATCH(B1)"}, {row: 0, col: 1, input: "2"},
    {row: 0, col: 2, input: "=WATCH(D1)"}, {row: 0, col: 3, input: "3"}, {row: 0, col: 4, input: "=A1+C1"},
  ]});
  calls.length = 0;
  const retained = readStoredCell(runtime.read().state.calculation.cells["sheet-1"], 0, 2);
  await write(runtime, 0, 1, "8");
  expect(calls).toEqual(["0"]);
  expect(value(runtime, 0, 4)).toEqual({kind: "number", value: 11});
  const current = readStoredCell(runtime.read().state.calculation.cells["sheet-1"], 0, 2);
  expect(current.present && current.value).toBe(retained.present && retained.value);
  calls.length = 0;
  await write(runtime, 5, 5, "unrelated");
  expect(calls).toEqual([]);
});

it("retries blocked spills and invalidates readers of newly projected cells", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "={1,2}+D1"}, {row: 0, col: 1, input: "blocked"}, {row: 1, col: 0, input: "=B1"},
  ]});
  expect(value(runtime)).toMatchObject({kind: "error", type: "#SPILL!"});
  await write(runtime, 0, 1, "");
  expect(value(runtime, 1)).toEqual({kind: "number", value: 2});
  await write(runtime, 0, 3, "5");
  expect(value(runtime, 1)).toEqual({kind: "number", value: 7});
  await write(runtime, 0, 0, "4");
  expect(value(runtime, 0, 1)).toBeNull();
  expect(value(runtime, 1)).toEqual({kind: "number", value: 0});
});

it("matches forced full derivation through a seeded dynamic-reference and spill timeline", async () => {
  const packs = [logical, reference];
  const registry = createFormulaEnvironment(packs);
  const runtime = new WorkbookRuntime({formulaFunctionPacks: packs}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "=IF(A11,B11,C11)"}, {row: 0, col: 1, input: "=INDIRECT(D11)"},
    {row: 0, col: 2, input: "=A1+B1"}, {row: 2, col: 0, input: "=IF(A11,{1,2},{3;4})+B11"},
    {row: 5, col: 0, input: "=B3+A4"}, {row: 10, col: 0, input: "1"},
    {row: 10, col: 1, input: "2"}, {row: 10, col: 2, input: "3"}, {row: 10, col: 3, input: "B11"},
  ]});
  let seed = 491;
  for (let step = 0; step < 50; step++) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    const col = seed % 4;
    const input = col === 3 ? (seed & 16 ? "B11" : "C11") : String((seed >>> 8) % (col === 0 ? 2 : 20));
    await write(runtime, 10, col, input);
    const state = runtime.read().state;
    const full = prepareCalculation({sheets: state.document.sheets, names: state.document.namedRanges,
      previousVolatileFormulas: state.calculation.volatileFormulas, previousSpillAnchors: state.calculation.spillAnchors, previousReadIndex: state.calculation.readIndex, previousCells: state.calculation.cells, previousPrograms: state.calculation.programs, previousDependencies: state.calculation.dependencies,
      changes: {}, settings: state.document.settings, registry, now: new Date(0), limits: DEFAULT_CALCULATION_LIMITS,
      budget: createCommandBudget(DEFAULT_CALCULATION_LIMITS), full: true});
    expect([...storedCells(state.calculation.cells["sheet-1"])]).toEqual([...storedCells(full.cells["sheet-1"])]);
  }
});

it("keeps the cells of a clean spill owner against a crossing projection that is entered later", async () => {
  // A2 ={1,2,3} shows A2:C2 and holds B2; B1 becomes ={4;5;6}, which would cover B2 (Excel 16.113.3 2026-10-10: the spill that
  // was showing keeps its cells and the newcomer is #SPILL!). Entering B1 as a plain value again releases nothing.
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 1, col: 0, input: "={1,2,3}"}, {row: 0, col: 1, input: "=5"},
  ]});
  await write(runtime, 0, 1, "={4;5;6}");
  expect(value(runtime, 0, 1)).toMatchObject({kind: "error", type: "#SPILL!"});
  expect(value(runtime, 1, 0)).toEqual({kind: "number", value: 1});
  expect(value(runtime, 1, 1)).toEqual({kind: "number", value: 2});
  expect(value(runtime, 2, 1)).toBeNull();
  await write(runtime, 0, 1, "=7");
  expect(value(runtime, 0, 1)).toEqual({kind: "number", value: 7});
  expect(value(runtime, 1, 0)).toEqual({kind: "number", value: 1});
  expect(value(runtime, 1, 1)).toEqual({kind: "number", value: 2});
  expect(value(runtime, 2, 1)).toBeNull();
});

it("maintains the volatile index as conditional execution changes and history restores it", async () => {
  let ticks = 0;
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [logical, {functions: [{
    id: "tick", canonicalName: "TICK", category: "test", volatile: true,
    impl: () => ({kind: "number", value: ++ticks}),
  }]}]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "=IF(B1,TICK(),0)"}, {row: 0, col: 1, input: "0"},
  ]});
  expect([...storedCells(runtime.read().state.calculation.volatileFormulas["sheet-1"])]).toEqual([]);
  await write(runtime, 0, 1, "1");
  expect(ticks).toBe(1);
  expect([...storedCells(runtime.read().state.calculation.volatileFormulas["sheet-1"])]).toEqual([[0, 0, true]]);
  await write(runtime, 5, 5, "unrelated");
  expect(ticks).toBe(2);
  const before = runtime.read();
  const changed = await write(runtime, 0, 1, "0");
  expect([...storedCells(runtime.read().state.calculation.volatileFormulas["sheet-1"])]).toEqual([]);
  if (changed.status !== "committed") throw Error("Expected commit");
  await runtime.restore(changed.commit.history, "undo");
  expect(runtime.read().state).toBe(before.state);
  expect(ticks).toBe(2);
  await write(runtime, 5, 5, "another");
  expect(ticks).toBe(3);
});

it("maintains spill-anchor indexes across resize, replacement, and history", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await write(runtime, 0, 0, "={1,2}");
  expect([...storedCells(runtime.read().state.calculation.spillAnchors["sheet-1"])]).toEqual([[0, 0, {height: 1, width: 2}]]);
  await write(runtime, 0, 0, "={1;2;3}");
  expect([...storedCells(runtime.read().state.calculation.spillAnchors["sheet-1"])]).toEqual([[0, 0, {height: 3, width: 1}]]);
  const before = runtime.read();
  const changed = await write(runtime, 0, 0, "8");
  expect([...storedCells(runtime.read().state.calculation.spillAnchors["sheet-1"])]).toEqual([]);
  if (changed.status !== "committed") throw Error("Expected commit");
  await runtime.restore(changed.commit.history, "undo");
  expect(runtime.read().state).toBe(before.state);
  await write(runtime, 0, 0, "");
  expect(value(runtime, 2, 0)).toBeNull();
  expect([...storedCells(runtime.read().state.calculation.spillAnchors["sheet-1"])]).toEqual([]);
});
