import { WorkbookRuntime } from "../src/WorkbookRuntime";
import { prepareCalculation } from "../src/features/calculation";
import { createFormulaEnvironment } from "../src/formula-environment";
import { DEFAULT_CALCULATION_LIMITS, createCalculationBudget } from "../src/model/calculation-limits";
import assert from "node:assert/strict";
import { readStoredCell, storedCells } from "../src/internal/cell-store";

const count = 10_000;
const runtime = new WorkbookRuntime({}, () => {});
const setup = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: count}, (_, row) => [
  {row, col: 0, input: String(row)}, {row, col: 1, input: `=A${row + 1}*2`},
]).flat()});
assert.equal(setup.status, "committed", "Benchmark setup must commit before measuring.");
assert.equal([...storedCells(runtime.read().state.calculation.programs["sheet-1"])].length, count,
  "Benchmark must contain the advertised formula population.");
const registry = createFormulaEnvironment([]);
let incremental = 0, full = 0;
for (let step = 0; step < 12; step++) {
  let start = performance.now();
  const edited = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: String(step + 1)}]});
  const elapsed = performance.now() - start;
  assert.equal(edited.status, "committed", "Rejected commands are not timing samples.");
  if (step > 1) incremental += elapsed;
  const state = runtime.read().state;
  start = performance.now();
  const rebuilt = prepareCalculation({sheets: state.document.sheets, names: state.document.namedRanges,
    previousVolatileFormulas: state.calculation.volatileFormulas, previousSpillAnchors: state.calculation.spillAnchors, previousReadIndex: state.calculation.readIndex, previousCells: state.calculation.cells, previousPrograms: state.calculation.programs, previousDependencies: state.calculation.dependencies,
    changes: {}, settings: state.document.settings, registry, now: new Date(0), limits: DEFAULT_CALCULATION_LIMITS,
    budget: createCalculationBudget(DEFAULT_CALCULATION_LIMITS), full: true});
  if (step > 1) full += performance.now() - start;
  // Correctness checks stay outside both measured intervals.
  for (const row of [0, count - 1]) {
    const expected = {kind: "number", value: (row === 0 ? step + 1 : row) * 2};
    const incrementalCell = readStoredCell(state.calculation.cells["sheet-1"], row, 1);
    const rebuiltCell = readStoredCell(rebuilt.cells["sheet-1"], row, 1);
    assert.equal(incrementalCell.present, true); assert.equal(rebuiltCell.present, true);
    if (incrementalCell.present && rebuiltCell.present) {
      assert.deepEqual(incrementalCell.value.value, expected);
      assert.deepEqual(rebuiltCell.value.value, expected);
    }
  }
}
console.log(JSON.stringify({formulas: count, samples: 10, incrementalCommandMeanMs: incremental / 10, fullDerivationMeanMs: full / 10}));
