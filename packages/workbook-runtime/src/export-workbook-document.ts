import { CALCULATION_SEMANTICS_VERSION } from "./model/calculation-semantics";
import { planOrderedStoredCells, type CellStore } from "./internal/cell-store";
import { ownData, createOwnedArrayBuilder, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import type { AuthoredCell, CalculatedCell, WorkbookState } from "./model/workbook";
import type { WorkbookDocument } from "./workbook-document";

type Collection<T, Collected extends boolean> = Collected extends true
  ? readonly {readonly row: number; readonly col: number; readonly data: Immutable<T>}[]
  : Iterable<{readonly row: number; readonly col: number; readonly data: Immutable<T>}>;

/** One canonical sheet/catalogue projection. DTO collection retains its budgeted
 * ownership traversal; readers supply reusable, unobserved record iterables. */
export function* planWorkbookDocumentProjection<Collected extends boolean>(state: Immutable<WorkbookState>,
  collect: <T>(store: CellStore<T>) => Generator<void, Collection<T, Collected>, unknown>, budget?: CalculationBudget) {
  const sheets: Record<string, Omit<Immutable<WorkbookState["document"]["sheets"][string]>, "cells"> & {readonly cells: Collection<AuthoredCell, Collected>}> = Object.create(null);
  const formulaEvaluations: Record<string, Collection<WorkbookState["evaluation"], Collected>> = Object.create(null);
  const cells: Record<string, Collection<CalculatedCell, Collected>> = Object.create(null);
  for (const id of state.document.sheetOrder) {
    budget?.charge("maxMaterializedCells", 3);
    const {cells: authored, ...metadata} = state.document.sheets[id];
    sheets[id] = Object.freeze({...metadata, cells: yield* collect(authored)});
    formulaEvaluations[id] = yield* collect(state.calculation.formulaEvaluations[id] ?? null);
    cells[id] = yield* collect(state.calculation.cells[id] ?? null);
  }
  budget?.charge("maxMaterializedCells", state.automaticRows?.length ?? 0);
  return Object.freeze({...state.document, sheets: Object.freeze(sheets), results: Object.freeze({...(state.automaticRows?.length ? {automaticRows: state.automaticRows} : {}),
    evaluation: Object.freeze({...state.evaluation, calculationSemantics: CALCULATION_SEMANTICS_VERSION}),
    formulaEvaluations: Object.freeze(formulaEvaluations), cells: Object.freeze(cells), pivots: state.calculation.pivots, filteredRows: state.calculation.filteredRows})});
}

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
  return ownData(yield* planWorkbookDocumentProjection<true>(state, records, budget));
}

export function exportWorkbookDocument(state: Immutable<WorkbookState>, budget: CalculationBudget): Immutable<WorkbookDocument> {
  const plan = planExportWorkbookDocument(state, budget);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
