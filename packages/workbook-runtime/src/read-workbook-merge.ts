import type { CellRange } from "@msheet/core/types";
import { doBoundsIntersect, normalizeBounds } from "@msheet/core/bounds";
import type { MergeSelectionMode } from "@msheet/core/merges";
import { inspectCellMerge, validateCellMergeRange } from "./features/cell-merge-plan";
import { ownData, type Immutable } from "./internal/owned-data";
import type { WorkbookState } from "./model/workbook";
import { CalculationLimitError, type CalculationBudget } from "./model/calculation-limits";

export interface WorkbookMergeAvailability {
  readonly status: "available" | "unchanged" | "unavailable";
  readonly requiresDiscard: boolean;
  readonly code?: "worksheetProtected" | "invalidMerge" | "calculationLimit";
}
export interface WorkbookMergeOptions {
  readonly hasMerge: boolean;
  readonly canUnmerge: boolean;
  readonly modes: Readonly<Record<MergeSelectionMode, WorkbookMergeAvailability>>;
}

export function readWorkbookMergeOptions(state: Immutable<WorkbookState>, sheetId: string, range: Immutable<CellRange>, budget: CalculationBudget): Immutable<WorkbookMergeOptions> {
  const sheet = state.document.sheets[sheetId];
  if (!sheet) throw new RangeError("Snapshot worksheet does not exist.");
  const grid = {rows: sheet.gridRows, cols: sheet.gridCols}, bounds = validateCellMergeRange(range, grid);
  let hasMerge = false;
  for (const merge of Object.values(sheet.merges)) {
    budget.charge("maxCellReads", 1);
    if (doBoundsIntersect(bounds, normalizeBounds(merge))) {hasMerge = true; break;}
  }
  const read = (mode: MergeSelectionMode): WorkbookMergeAvailability => {
    if (sheet.protection) return {status: "unavailable", requiresDiscard: false, code: "worksheetProtected"};
    try {
      const inspection = inspectCellMerge({cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null, merges: sheet.merges, grid,
        blocked: (function* () {
          for (const table of Object.values(state.document.tables)) {
            budget.charge("maxCellReads", 1);
            if (table.sheetId === sheetId) yield table.range;
          }
          for (const region of state.calculation.generated[sheetId]?.regions ?? []) yield region.range;
        })()}, range, mode, budget);
      return {status: inspection.changed ? "available" : "unchanged", requiresDiscard: inspection.requiresDiscard};
    } catch (error) {
      if (error instanceof CalculationLimitError) return {status: "unavailable", requiresDiscard: false, code: "calculationLimit"};
      if (error instanceof TypeError) return {status: "unavailable", requiresDiscard: false, code: "invalidMerge"};
      throw error;
    }
  };
  return ownData({hasMerge, canUnmerge: hasMerge && !sheet.protection, modes: {all: read("all"), horizontal: read("horizontal"), vertical: read("vertical")}});
}
