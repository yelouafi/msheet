import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareCalculation } from "../features/calculation";
import { readStoredCell } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";
import { createFormulaEnvironment } from "../formula-environment";
import { strictReload } from "./helpers/strict-reload";
import { createCommandBudget, resolveCalculationLimits } from "../model/calculation-limits";

it("shows #CALC! without spilling when the destination occupancy check exhausts the formula's own reads, and reloads strictly", async () => {
  const calculationLimits = {maxCellReads: 20};
  const runtime = new WorkbookRuntime({calculationLimits}, () => {});
  const result = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: `={${Array.from({length: 100}, () => "1").join(",")}}`},
  ]});
  expect(result.status).toBe("committed");
  const snapshot = runtime.snapshot();
  expect(snapshot.cell("sheet-1", {row: 0, col: 0})?.value).toMatchObject({kind: "error", type: "#CALC!"});
  expect(snapshot.cell("sheet-1", {row: 0, col: 1})?.value).toBeUndefined();
  const reloaded = strictReload(runtime, {calculationLimits}, [{sheetId: "sheet-1", row: 0, col: 0}]);
  expect(reloaded.report).toMatchObject({resourceErrors: 1, changedCells: 0});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "7"}]})).status).toBe("committed");
});

it("bounds merge occupancy checks during array projection: the anchor is a #CALC! with no spill", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "={1,2}"}]})).status).toBe("committed");
  const state = runtime.read().state, limits = resolveCalculationLimits({maxDependencyEdges: 10});
  const merges = Object.fromEntries(Array.from({length: 30}, (_, row) => [String(row), {
    start: {row: row + 2, col: 0}, end: {row: row + 2, col: 1},
  }]));
  const result = prepareCalculation({
    sheets: {...state.document.sheets, "sheet-1": {...state.document.sheets["sheet-1"], merges}},
    names: state.document.namedRanges, previousVolatileFormulas: state.calculation.volatileFormulas,
    previousSpillAnchors: state.calculation.spillAnchors, previousReadIndex: state.calculation.readIndex,
    previousCells: state.calculation.cells, previousPrograms: state.calculation.programs,
    previousDependencies: state.calculation.dependencies, changes: {}, settings: state.document.settings,
    registry: createFormulaEnvironment([]), now: new Date(0), limits, budget: createCommandBudget(limits), full: true,
  });
  const anchor = readStoredCell<CalculatedCell>(result.cells["sheet-1"], 0, 0), child = readStoredCell<CalculatedCell>(result.cells["sheet-1"], 0, 1);
  expect(anchor.present && anchor.value.value).toMatchObject({kind: "error", type: "#CALC!"});
  expect(child.present).toBe(false);
});
