import {PackedCellCodec} from "../internal/packed-cell-codec";
import type { GeneratedReferenceRegion } from "../model/generated-reference-region";
import { rewriteStructuralGeneratedFormulaReferences } from "./structural-generated-formula-references";
import { CellEditor, storedCells, type CellStore } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import type { AxisSplice } from "../internal/axis-splice";
import type { CalculationBudget } from "../model/calculation-limits";
import { rewriteStructuralFormulaReferences } from "./structural-formula-references";

/** Read current authored cells, including relocated formulas absent from the old
 * calculation index. This stage changes formula text without evaluating it. */
export function* planStructuralCellFormulas(cells: CellStore<AuthoredCell>, hostSheetName: string, targetSheetName: string,
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget, generatedRegions?: readonly GeneratedReferenceRegion[]) {
  let work = 0;
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  for (const [row, col, cell] of storedCells<AuthoredCell>(cells)) {
    if (++work % 128 === 0) yield;
    budget.charge("maxCellReads", 1);
    if (cell.content.kind !== "formula") continue;
    const formula = generatedRegions?.length ? rewriteStructuralGeneratedFormulaReferences(cell.content.formula, hostSheetName, targetSheetName, generatedRegions, axis, splice, budget)
      : rewriteStructuralFormulaReferences(cell.content.formula, hostSheetName, targetSheetName, axis, splice, budget);
    if (formula === cell.content.formula) continue;
    budget.charge("maxMaterializedCells", 1);
    editor.set(row, col, {...cell, content: {kind: "formula", formula}});
  }
  return yield* editor.planFinish();
}

export function prepareStructuralCellFormulas(...args: Parameters<typeof planStructuralCellFormulas>) {
  const plan = planStructuralCellFormulas(...args);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
