import { resolvePivotRangeSourceGeometry } from "@msheet/pivot";
import { normalizeBounds } from "@msheet/core/bounds";
import type { PivotSource, WorkbookState } from "./model/workbook";
import { AxisSplice } from "./internal/axis-splice";
import { projectStructuralRange } from "./internal/structural-range";
import { ownData, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import { readCandidateDomainCell } from "./features/candidate-cell";

/** Capture disappearing headers from the original settled version. Converted
 * region schemas then pass through ordinary structural source projection. */
export function prepareStructuralPivotSchemas(state: Immutable<WorkbookState>, sheetId: string,
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget) {
  if (axis !== "row" || splice.kind !== "delete") return state.document;
  let sources: Record<string, Immutable<PivotSource>> | undefined;
  for (const source of Object.values(state.document.pivotSources)) {
    budget.charge("maxCellReads", 1);
    if (source.kind !== "range" || source.sheetId !== sheetId) continue;
    const header = normalizeBounds(source.range).topLeft.row;
    if (splice.mapIndex(header) !== null || !projectStructuralRange(source.range, axis, splice)) continue;
    const sheet = state.document.sheets[sheetId];
    budget.charge("maxMaterializedCells", source.fieldIds.length);
    const geometry = resolvePivotRangeSourceGeometry(source, {grid: {rows: sheet.gridRows, cols: sheet.gridCols},
      getCellData: (id, row, col) => {
        if (id !== sheetId) throw new TypeError("Unexpected Pivot schema worksheet.");
        return readCandidateDomainCell({cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null,
          generated: state.calculation.generated[sheetId]}, row, col, budget);
      }});
    if (!sources) {budget.charge("maxMaterializedCells", Object.keys(state.document.pivotSources).length); sources = {...state.document.pivotSources};}
    sources[source.id] = ownData({...geometry, id: source.id, kind: "region" as const,
      revision: source.revision, refreshPolicy: source.refreshPolicy});
  }
  return sources ? ownData({...state.document, pivotSources: sources}) : state.document;
}
