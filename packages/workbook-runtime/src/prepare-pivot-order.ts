import {orderPivotRefreshIds} from "./features/pivot-refresh-order";
import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import { getSpreadsheetTableDataBodyBounds } from "@msheet/core/tables";
import { preparePivotDependencyOrder } from "./features/pivot-dependencies";
import { storedCellCoordinatesInRange, readStoredCell } from "./internal/cell-store";
import type { Immutable } from "./internal/owned-data";
import type { WorkbookState, CalculatedCell } from "./model/workbook";
import type { CalculationDependencies, CalculationRangeRead } from "./model/calculation-dependencies";
import type { CalculationBudget } from "./model/calculation-limits";
import { formulaLocationKey } from "./features/formula-order";

/** Root adapter from one candidate's complete observed calculation to the
 * scoped dependency planner. No lifecycle authority enters that planner. */
export function prepareCandidatePivotOrder(state: Immutable<WorkbookState>, refreshIds: readonly string[], budget: CalculationBudget) {
  if (!refreshIds.length) return preparePivotDependencyOrder({formulas: [], pivots: [], budget});
  function range(sheetId: string, bounds: RectBounds): CalculationRangeRead {
    const sheet = state.document.sheets[sheetId];
    if (!sheet) throw new Error("Pivot dependency references a missing sheet.");
    return {sheet: sheet.name, top: bounds.topLeft.row, left: bounds.topLeft.col, bottom: bounds.bottomRight.row, right: bounds.bottomRight.col};
  }
  const formulas: Parameters<typeof preparePivotDependencyOrder>[0]["formulas"][number][] = [];
  for (const [sheetId, programs] of Object.entries(state.calculation.programs)) {
    for (const [row, col] of storedCellCoordinatesInRange(programs, 0, 0, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER)) {
      const cell = readStoredCell<CalculatedCell>(state.calculation.cells[sheetId] ?? null, row, col);
      const spill = cell.present && cell.value.spill?.kind === "anchor" ? cell.value.spill : undefined;
      const dependencies = readStoredCell<CalculationDependencies>(state.calculation.dependencies[sheetId] ?? null, row, col);
      budget.charge("maxDependencyEdges", 1 + (dependencies.present ? dependencies.value.values.length + dependencies.value.occupancy.length : 0));
      formulas.push({id: formulaLocationKey({sheetId, row, col}),
        output: range(sheetId, {topLeft: {row, col}, bottomRight: {row: row + (spill?.height ?? 1) - 1, col: col + (spill?.width ?? 1) - 1}}),
        reads: dependencies.present ? [...dependencies.value.values, ...dependencies.value.occupancy] : [],
      });
    }
  }
  const pivots = orderPivotRefreshIds(state.document.pivotTables, state.document.sheetOrder, refreshIds, budget).map((id, priority) => {
    const pivot = state.document.pivotTables[id];
    if (!pivot) throw new Error("Pivot dependency references a missing PivotTable.");
    const source = state.document.pivotSources[pivot.sourceId];
    if (!source) throw new Error("Pivot dependency references a missing source.");
    let sourceRange: CalculationRangeRead | null;
    if (source.kind === "range") sourceRange = range(source.sheetId, normalizeBounds(source.range));
    else if (source.kind === "region") sourceRange = source.dataRange ? range(source.sheetId, normalizeBounds(source.dataRange)) : null;
    else {
      const table = state.document.tables[source.tableId];
      if (!table) throw new Error("Pivot dependency references a missing table.");
      const bounds = getSpreadsheetTableDataBodyBounds(table);
      sourceRange = bounds ? range(table.sheetId, bounds) : null;
    }
    const layout = state.calculation.pivots[pivot.id]?.layout;
    const output = layout?.width && layout.height ? range(pivot.sheetId, {
      topLeft: pivot.anchor, bottomRight: {row: pivot.anchor.row + layout.height - 1, col: pivot.anchor.col + layout.width - 1},
    }) : null;
    return {id: pivot.id, source: sourceRange, output, priority};
  });
  return preparePivotDependencyOrder({formulas, pivots, budget});
}
