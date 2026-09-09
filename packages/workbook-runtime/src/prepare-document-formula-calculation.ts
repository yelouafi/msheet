import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { ownData, type Immutable } from "./internal/owned-data";
import { readStoredCell, storedCells, type CellChange, type CellStore } from "./internal/cell-store";
import type { AuthoredCell, FormulaEvaluationInput, WorkbookState } from "./model/workbook";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import { planCalculatedState } from "./prepare-calculated-state";
import {runPivotCalculationPlan} from "./internal/pivot-calculation-plan";

/** Private calculation stage over already validated authored owners and Pivot
 * captures. Supplied evaluation records replay native calculations exactly;
 * absent records calculate from the candidate's explicit evaluation stamp.
 * This does not validate saved results or authorize runtime publication. */
export function prepareDocumentFormulaCalculation(...args: Parameters<typeof planDocumentFormulaCalculation>) {
  return runPivotCalculationPlan(planDocumentFormulaCalculation(...args));
}

export function* planDocumentFormulaCalculation(candidate: Immutable<WorkbookState>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget,
  replayEvaluations?: Readonly<Record<string, CellStore<FormulaEvaluationInput>>>) {
  const changes: Record<string, CellChange<AuthoredCell>[]> = Object.create(null);
  for (const [id, sheet] of Object.entries(candidate.document.sheets)) {
    const entries: CellChange<AuthoredCell>[] = [];
    for (const [row, col, value] of storedCells<AuthoredCell>(sheet.cells)) {
      budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
      // Annotation/format-only cells need no literal cache. Preserve their
      // sparse representation while still rebuilding every nonempty literal
      // value required by formulas authored after this document is loaded.
      if (value.content.kind === "literal" && value.content.value === null) {
        budget.charge("maxCellReads", 1);
        if (!readStoredCell(candidate.calculation.cells[id] ?? null, row, col).present) continue;
      }
      entries.push({row, col, before: {present: false}, after: {present: true, value}});
    }
    changes[id] = entries;
  }
  const empty = ownData({...candidate, calculation: {...candidate.calculation, cells: {}, programs: {}, dependencies: {},
    readIndex: {}, volatileFormulas: {}, spillAnchors: {}, formulaEvaluations: {}}});
  const prepared = yield* planCalculatedState(empty, changes, registry, limits, new Date(candidate.evaluation.time), budget, false,
    {replayEvaluations});
  return prepared;
}
