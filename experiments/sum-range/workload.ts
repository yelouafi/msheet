import {WorkbookRuntime} from "../../packages/workbook-runtime/src/WorkbookRuntime";
import {FORMULA_FUNCTION_PACKS} from "../../packages/formula-packs-full-preset/src/index";
import {readStoredCell} from "../../packages/workbook-runtime/src/internal/cell-store";

type Metric = {ms: number; count: number};
declare global { var __rangeProfile: Record<string, Metric> | undefined; }

export async function runRangeWorkload(formulas: number, cells: number) {
  const sheetId = "sheet-1";
  const runtime = new WorkbookRuntime({rows: Math.max(formulas, cells) + 1, cols: 3,
    formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  try {
    const writes = [];
    for (let row = 0; row < cells; row++) writes.push({row, col: 0, input: "1"});
    for (let row = 0; row < formulas; row++) writes.push({row, col: 1, input: `=SUM(A1:A${cells})`});
    const setup = await runtime.execute({kind: "cells.write", sheetId, writes});
    if (setup.status !== "committed") throw Error("setup rejected");
    const rows = [];
    for (let step = 0; step < 8; step++) {
      globalThis.__rangeProfile = {};
      const start = performance.now();
      const outcome = await runtime.execute({kind: "cells.write", sheetId,
        writes: [{row: 0, col: 0, input: String(step + 2)}]});
      const totalMs = performance.now() - start;
      if (outcome.status !== "committed") throw Error("edit rejected");
      const state = runtime.read().state;
      for (let row = 0; row < formulas; row++) {
        const cell = readStoredCell(state.calculation.cells[sheetId], row, 1);
        const stamp = readStoredCell(state.calculation.formulaEvaluations[sheetId], row, 1);
        const trace = readStoredCell(state.calculation.dependencies[sheetId], row, 1);
        if (!cell.present || cell.value.value?.kind !== "number" || cell.value.value.value !== cells + step + 1
          || !stamp.present || stamp.value !== state.evaluation || !trace.present) throw Error(`wrong result at ${row}`);
      }
      if (step >= 3) rows.push({totalMs, metrics: globalThis.__rangeProfile});
    }
    return rows;
  } finally { globalThis.__rangeProfile = undefined; runtime.dispose(); }
}

if (typeof window !== "undefined") Object.assign(window, {runRangeWorkload});
