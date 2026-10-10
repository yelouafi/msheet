import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { ownData, type Immutable } from "./internal/owned-data";
import {CellStoreBuilder} from "./internal/cell-store-builder";
import { readStoredCell, storedCells, type CellChange, type CellStore } from "./internal/cell-store";
import type { AuthoredCell, CalculatedCell, FormulaEvaluationInput, WorkbookState } from "./model/workbook";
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
  const literalCells: Record<string, CellStore<CalculatedCell>> = Object.create(null);
  let work = 0;
  for (const [id, sheet] of Object.entries(candidate.document.sheets)) {
    const entries: CellChange<AuthoredCell>[] = [];
    const literals = new CellStoreBuilder<CalculatedCell>();
    for (const [row, col, value] of storedCells<AuthoredCell>(sheet.cells)) {
      budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
      if (++work % 128 === 0) yield;
      // Annotation/format-only cells need no literal cache. Preserve their
      // sparse representation while still rebuilding every nonempty literal
      // value required by formulas authored after this document is loaded.
      if (value.content.kind === "literal" && value.content.value === null) {
        budget.charge("maxCellReads", 1);
        if (!readStoredCell(candidate.calculation.cells[id] ?? null, row, col).present) continue;
      }
      // Seed independently from authored values. Only formulas need compilation
      // and dependency preparation; saved result agreement is checked later.
      if (value.content.kind === "literal") literals.add(row, col, {value: value.content.value});
      else entries.push({row, col, before: {present: false}, after: {present: true, value}});
    }
    changes[id] = entries;
    literalCells[id] = yield* literals.planFinish();
  }
  // The saved spills are the claims the recomputation ranks colliding spills by (see claimHolder in
  // calculation.ts); everything else of the saved results is only verified afterwards.
  const claims: Record<string, CellStore<{readonly height: number; readonly width: number}>> = Object.create(null);
  for (const [id, sheet] of Object.entries(candidate.document.sheets)) {
    const held = new CellStoreBuilder<{readonly height: number; readonly width: number}>();
    for (const [row, col, saved] of storedCells<CalculatedCell>(candidate.calculation.cells[id] ?? null)) {
      budget.charge("maxCellReads", 1);
      if (++work % 128 === 0) yield;
      const authored = saved.spill?.kind === "anchor" ? readStoredCell<AuthoredCell>(sheet.cells, row, col) : undefined;
      if (saved.spill?.kind === "anchor" && authored?.present && authored.value.content.kind === "formula")
        held.add(row, col, {height: saved.spill.height, width: saved.spill.width});
    }
    claims[id] = yield* held.planFinish();
  }
  const empty = ownData({...candidate, calculation: {...candidate.calculation, cells: literalCells, programs: {}, dependencies: {},
    readIndex: {}, volatileFormulas: {}, spillAnchors: claims, formulaEvaluations: {}}});
  const prepared = yield* planCalculatedState(empty, changes, registry, limits, new Date(candidate.evaluation.time), budget, false,
    {replayEvaluations});
  return prepared;
}
