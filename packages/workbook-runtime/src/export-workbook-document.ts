import { storedCells, type CellStore } from "./internal/cell-store";
import { ownData, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import type { WorkbookState } from "./model/workbook";
import type { WorkbookDocument, WorkbookDocumentSheet, WorkbookDocumentResultCell } from "./workbook-document";

/** Materialize logical sparse records only; never enumerate a worksheet grid.
 * All output is owned and returned only after complete budgeted traversal. */
export function exportWorkbookDocument(state: Immutable<WorkbookState>, budget: CalculationBudget): Immutable<WorkbookDocument> {
  function records<T>(store: CellStore<T>) {
    const result: {row: number; col: number; data: Immutable<T>}[] = [];
    for (const [row, col, data] of storedCells<T>(store)) {
      budget.charge("maxCellReads", 1);
      budget.charge("maxMaterializedCells", 1);
      result.push({row, col, data});
    }
    return result;
  }
  const sheets: Record<string, Immutable<WorkbookDocumentSheet>> = Object.create(null);
  const formulaEvaluations: WorkbookDocument["results"]["formulaEvaluations"] = Object.create(null);
  const cells: Record<string, readonly WorkbookDocumentResultCell[]> = Object.create(null);
  for (const id of state.document.sheetOrder) {
    budget.charge("maxMaterializedCells", 3);
    const {cells: authored, ...metadata} = state.document.sheets[id];
    sheets[id] = {...metadata, cells: records(authored)};
    formulaEvaluations[id] = records(state.calculation.formulaEvaluations[id] ?? null);
    cells[id] = records(state.calculation.cells[id] ?? null);
  }
  budget.charge("maxMaterializedCells", state.automaticRows?.length ?? 0);
  return ownData({...state.document, sheets, results: {...(state.automaticRows?.length ? {automaticRows: state.automaticRows} : {}), evaluation: state.evaluation,
    formulaEvaluations, cells, pivots: state.calculation.pivots, filteredRows: state.calculation.filteredRows}});
}
