import { WorkbookRuntime } from "../src/WorkbookRuntime";
import { prepareCalculation } from "../src/features/calculation";
import { createFormulaEnvironment } from "../src/formula-environment";
import { DEFAULT_CALCULATION_LIMITS, createCalculationBudget } from "../src/model/calculation-limits";

const count = 10_000;
const runtime = new WorkbookRuntime({}, () => {});
await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: count}, (_, row) => [
  {row, col: 0, input: String(row)}, {row, col: 1, input: `=A${row + 1}*2`},
]).flat()});
const registry = createFormulaEnvironment([]);
let incremental = 0, full = 0;
for (let step = 0; step < 12; step++) {
  let start = performance.now();
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: String(step + 1)}]});
  const elapsed = performance.now() - start;
  if (step > 1) incremental += elapsed;
  const state = runtime.read().state;
  start = performance.now();
  prepareCalculation({sheets: state.document.sheets, names: state.document.namedRanges,
    previousVolatileFormulas: state.calculation.volatileFormulas, previousSpillAnchors: state.calculation.spillAnchors, previousReadIndex: state.calculation.readIndex, previousCells: state.calculation.cells, previousPrograms: state.calculation.programs, previousDependencies: state.calculation.dependencies,
    changes: {}, settings: state.document.settings, registry, now: new Date(0), limits: DEFAULT_CALCULATION_LIMITS,
    budget: createCalculationBudget(DEFAULT_CALCULATION_LIMITS), full: true});
  if (step > 1) full += performance.now() - start;
}
console.log(JSON.stringify({formulas: count, samples: 10, incrementalCommandMeanMs: incremental / 10, fullDerivationMeanMs: full / 10}));
