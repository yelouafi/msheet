import {ownData, type Immutable} from "./internal/owned-data";
import type {WorkbookState} from "./model/workbook";
import type {CalculationBudget} from "./model/calculation-limits";

/** Retained report identity and extent only; no refresh or cell materialization. */
export function readPivotReports(state: Immutable<WorkbookState>, budget: CalculationBudget) {
  return ownData(Object.values(state.document.pivotTables).map(pivot => {
    budget.charge("maxMaterializedCells", 1);
    const result = state.calculation.pivots[pivot.id], layout = result?.layout;
    return {id: pivot.id, sourceId: pivot.sourceId, name: pivot.name, sheetId: pivot.sheetId, anchor: pivot.anchor,
      range: layout?.width && layout.height ? {start: pivot.anchor,
        end: {row: pivot.anchor.row + layout.height - 1, col: pivot.anchor.col + layout.width - 1}} : null};
  }));
}
export type WorkbookPivotReport = ReturnType<typeof readPivotReports>[number];
