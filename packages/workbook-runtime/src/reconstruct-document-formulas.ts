import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { ownData, type Immutable } from "./internal/owned-data";
import { storedCells, type CellChange } from "./internal/cell-store";
import type { AuthoredCell, WorkbookState } from "./model/workbook";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import { prepareCalculatedState } from "./prepare-calculated-state";
import { validateDocumentResultAgreement } from "./features/document-result-agreement";
import { prepareCandidatePivotOrder } from "./prepare-pivot-order";

/** Bootstrap from authored cells, not serialized programs/indexes. The caller
 * supplies validated retained formula inputs, Pivot outputs and visibility.
 * Saved results must agree; whole-workbook invariants remain caller checks. */
export function reconstructDocumentFormulas(candidate: Immutable<WorkbookState>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget) {
  const changes: Record<string, CellChange<AuthoredCell>[]> = Object.create(null);
  for (const [id, sheet] of Object.entries(candidate.document.sheets)) {
    const entries: CellChange<AuthoredCell>[] = [];
    for (const [row, col, value] of storedCells<AuthoredCell>(sheet.cells)) {
      budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
      entries.push({row, col, before: {present: false}, after: {present: true, value}});
    }
    changes[id] = entries;
  }
  const empty = ownData({...candidate, calculation: {...candidate.calculation, cells: {}, programs: {}, dependencies: {},
    readIndex: {}, volatileFormulas: {}, spillAnchors: {}, formulaEvaluations: {}}});
  const prepared = prepareCalculatedState(empty, changes, registry, limits, new Date(candidate.evaluation.time), budget, false,
    {replayEvaluations: candidate.calculation.formulaEvaluations});
  if (prepared.status !== "prepared") return prepared;
  for (const id of Object.keys(candidate.calculation.cells)) {
    if (!Object.hasOwn(candidate.document.sheets, id)) throw new TypeError("Saved calculation references a missing sheet.");
  }
  for (const [id, sheet] of Object.entries(candidate.document.sheets)) {
    const rebuilt = prepared.state.document.sheets[id];
    if (rebuilt.gridRows !== sheet.gridRows || rebuilt.gridCols !== sheet.gridCols) throw new TypeError("Reconstructed calculation exceeds the saved grid.");
    validateDocumentResultAgreement(sheet.cells, candidate.calculation.cells[id] ?? null, prepared.state.calculation.cells[id] ?? null, budget);
  }
  const automatic = Object.values(candidate.document.pivotTables)
    .filter(owner => candidate.document.pivotSources[owner.sourceId]?.refreshPolicy === "onSourceChange")
    .map(owner => owner.id);
  const order = prepareCandidatePivotOrder(prepared.state, automatic, budget);
  if (order.status === "rejected") throw new TypeError(order.message);
  return prepared;
}
