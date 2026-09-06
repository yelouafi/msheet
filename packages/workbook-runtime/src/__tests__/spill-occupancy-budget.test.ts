import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareCalculation } from "../features/calculation";
import { createFormulaEnvironment } from "../formula-environment";
import { CalculationLimitError, createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

it("rejects destination occupancy exhaustion without publishing formula inputs or spill children", async () => {
  const runtime = new WorkbookRuntime({calculationLimits: {maxCellReads: 20}}, () => {});
  const before = runtime.read(); let publications = 0;
  runtime.subscribe(() => publications++);
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: `={${Array.from({length: 100}, () => "1").join(",")}}`},
  ]})).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.read()).toBe(before); expect(publications).toBe(0);
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "7"}]})).status).toBe("committed");
});

it("bounds merge occupancy checks during array projection", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "={1,2}"}]})).status).toBe("committed");
  const state = runtime.read().state, limits = resolveCalculationLimits({maxDependencyEdges: 10});
  const merges = Object.fromEntries(Array.from({length: 30}, (_, row) => [String(row), {
    start: {row: row + 2, col: 0}, end: {row: row + 2, col: 1},
  }]));
  expect(() => prepareCalculation({
    sheets: {...state.document.sheets, "sheet-1": {...state.document.sheets["sheet-1"], merges}},
    names: state.document.namedRanges, previousVolatileFormulas: state.calculation.volatileFormulas,
    previousSpillAnchors: state.calculation.spillAnchors, previousReadIndex: state.calculation.readIndex,
    previousCells: state.calculation.cells, previousPrograms: state.calculation.programs,
    previousDependencies: state.calculation.dependencies, changes: {}, settings: state.document.settings,
    registry: createFormulaEnvironment([]), now: new Date(0), limits, budget: createCalculationBudget(limits), full: true,
  })).toThrow(CalculationLimitError);
});
