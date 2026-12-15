import { getOwnerCellForBorderEdge, parseBorderEdgeKey } from "@msheet/core/borders";
import type { CellCoord, CellRange } from "@msheet/core/types";
import {spansWholeAxis} from "@msheet/core/cell-address";
import {projectRuleRangeToGrid} from "./features/grid-rule-ranges";
import { storedCellsInRange, type CellStore } from "./internal/cell-store";
import { ownData, type Immutable } from "./internal/owned-data";
import { readCandidateCell } from "./features/candidate-cell";
import type { CalculationBudget } from "./model/calculation-limits";
import type { AuthoredSheet } from "./model/workbook";

/** Sparse extent of published content and explicit cell/range presentation. Sheet
 * dimensions, row/column sizing and objects do not make cells used. */
export function readUsedRange(sheet: Immutable<Pick<AuthoredSheet, "gridRows" | "gridCols" | "merges" | "borderEdges" | "conditionalFormats" | "dataValidationRules">>, source: Parameters<typeof readCandidateCell>[0],
  budget: CalculationBudget, within?: Immutable<CellRange>): Immutable<CellRange> | null {
  const window = within ? {
    start: {row: Math.min(within.start.row, within.end.row), col: Math.min(within.start.col, within.end.col)},
    end: {row: Math.max(within.start.row, within.end.row), col: Math.max(within.start.col, within.end.col)},
  } : undefined;
  let top = Infinity, left = Infinity, bottom = -1, right = -1;
  const add = (coord: Readonly<CellCoord>) => {
    if (coord.row < 0 || coord.col < 0 || coord.row >= sheet.gridRows || coord.col >= sheet.gridCols) return;
    if (window && (coord.row < window.start.row || coord.col < window.start.col || coord.row > window.end.row || coord.col > window.end.col)) return;
    top = Math.min(top, coord.row); left = Math.min(left, coord.col);
    bottom = Math.max(bottom, coord.row); right = Math.max(right, coord.col);
  };
  const addRange = (range: Immutable<CellRange>) => {
    if (!window) {add(range.start); add(range.end); return;}
    const start = {row: Math.max(range.start.row, window.start.row, 0), col: Math.max(range.start.col, window.start.col, 0)};
    const end = {row: Math.min(range.end.row, window.end.row, sheet.gridRows - 1), col: Math.min(range.end.col, window.end.col, sheet.gridCols - 1)};
    if (start.row <= end.row && start.col <= end.col) {add(start); add(end);}
  };
  const visit = () => budget.charge("maxExpressionSteps", 1);
  const firstRow = window?.start.row ?? 0, firstCol = window?.start.col ?? 0;
  const lastRow = Math.min(window?.end.row ?? sheet.gridRows - 1, sheet.gridRows - 1);
  const lastCol = Math.min(window?.end.col ?? sheet.gridCols - 1, sheet.gridCols - 1);
  const layers: CellStore<unknown>[] = [source.cells, source.calculated, source.generated?.cells ?? null];
  for (const layer of layers) for (const [row, col] of storedCellsInRange(layer, firstRow, firstCol, lastRow, lastCol, visit)) {
    const cell = readCandidateCell(source, row, col, budget);
    if (!cell) continue;
    budget.charge("maxExpressionSteps", cell.input.length);
    if (cell.input.trim() !== "" || cell.value !== null || cell.spill !== undefined
      || cell.format && Object.values(cell.format).some(value => value !== undefined)) add({row, col});
  }
  for (const key in sheet.merges) {
    visit(); const merge = sheet.merges[key]; addRange(merge);
  }
  for (const key in sheet.borderEdges) {
    visit(); const ref = parseBorderEdgeKey(key); if (!ref) continue;
    for (const owner of ["start", "end"] as const) if (sheet.borderEdges[key][owner]) {
      const cell = getOwnerCellForBorderEdge(ref, owner); if (cell) add(cell);
    }
  }
  for (const rules of [sheet.conditionalFormats, sheet.dataValidationRules]) for (const rule of rules ?? []) {
    visit();
    for (const range of rule.ranges) {
      visit();
      if (spansWholeAxis(range, "row") || spansWholeAxis(range, "col")) continue;
      const clipped = projectRuleRangeToGrid(range, {rows: sheet.gridRows, cols: sheet.gridCols});
      if (clipped) addRange(clipped);
    }
  }
  return bottom < 0 ? null : ownData({start: {row: top, col: left}, end: {row: bottom, col: right}});
}
