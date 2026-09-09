import type { WorkbookState, PivotSource } from "./model/workbook";
import type { CellShift } from "./internal/cell-shift";
import { ownData, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import { capturePivotRangeSchema } from "./features/capture-pivot-range-schema";
import { projectCellShiftOwner } from "./features/cell-shift-sheet-geometry";

export function prepareCellShiftPivotSchemas(state: Immutable<WorkbookState>, sheetId: string, shift: CellShift, budget: CalculationBudget) {
  if (shift.axis !== "row" || shift.kind !== "delete") return state.document;
  const sheet = state.document.sheets[sheetId];
  if (!sheet) throw new TypeError("Missing cell shift Pivot source worksheet.");
  let sources: Record<string, Immutable<PivotSource>> | undefined;
  for (const source of Object.values(state.document.pivotSources)) {
    budget.charge("maxCellReads", 1);
    if (source.kind !== "range" || source.sheetId !== sheetId) continue;
    if (!projectCellShiftOwner(source.range, shift) || shift.mapCoordinate(source.range.start) !== null) continue;
    const converted = capturePivotRangeSchema(source, {grid: {rows: sheet.gridRows, cols: sheet.gridCols}, cells: sheet.cells,
      calculated: state.calculation.cells[sheetId] ?? null, generated: state.calculation.generated[sheetId]}, budget);
    if (!sources) {budget.charge("maxMaterializedCells", Object.keys(state.document.pivotSources).length); sources = {...state.document.pivotSources};}
    sources[source.id] = converted;
  }
  return sources ? ownData({...state.document, pivotSources: sources}) : state.document;
}
