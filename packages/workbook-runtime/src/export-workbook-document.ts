import { CALCULATION_SEMANTICS_VERSION } from "./model/calculation-semantics";
import { planOrderedStoredCells, type CellStore } from "./internal/cell-store";
import { ownData, createOwnedArrayBuilder, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import type { WorkbookState } from "./model/workbook";
import type { WorkbookDocument, WorkbookDocumentSheet, WorkbookDocumentResultCell } from "./workbook-document";

/** Materialize logical sparse records only; never enumerate a worksheet grid.
 * All output is owned and returned only after complete budgeted traversal. */
export function* planExportWorkbookDocument(state: Immutable<WorkbookState>, budget: CalculationBudget): Generator<void, Immutable<WorkbookDocument>, unknown> {
  function* records<T>(store: CellStore<T>) {
    const result = createOwnedArrayBuilder<{row: number; col: number; data: T}>();
    let count = 0;
    for (const [row, col, data] of yield* planOrderedStoredCells<T>(store)) {
      budget.charge("maxCellReads", 1);
      budget.charge("maxMaterializedCells", 1);
      result.append({row, col, data});
      if (++count % 128 === 0) yield;
    }
    return result.finish();
  }
  const sheets: Record<string, Immutable<WorkbookDocumentSheet>> = Object.create(null);
  const formulaEvaluations: WorkbookDocument["results"]["formulaEvaluations"] = Object.create(null);
  const cells: Record<string, readonly WorkbookDocumentResultCell[]> = Object.create(null);
  for (const id of state.document.sheetOrder) {
    budget.charge("maxMaterializedCells", 3);
    const {cells: authored, ...metadata} = state.document.sheets[id];
    sheets[id] = {...metadata, cells: yield* records(authored)};
    formulaEvaluations[id] = yield* records(state.calculation.formulaEvaluations[id] ?? null);
    cells[id] = yield* records(state.calculation.cells[id] ?? null);
  }
  budget.charge("maxMaterializedCells", state.automaticRows?.length ?? 0);
  return ownData({...state.document, sheets, results: {...(state.automaticRows?.length ? {automaticRows: state.automaticRows} : {}), evaluation: {...state.evaluation, calculationSemantics: CALCULATION_SEMANTICS_VERSION},
    formulaEvaluations, cells, pivots: state.calculation.pivots, filteredRows: state.calculation.filteredRows}});
}

export function exportWorkbookDocument(state: Immutable<WorkbookState>, budget: CalculationBudget): Immutable<WorkbookDocument> {
  const plan = planExportWorkbookDocument(state, budget);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
