import { isGridSize } from "@msheet/core/cell-address";
import type {CalculationBudget} from "../model/calculation-limits";

type Grid = {readonly rows: number; readonly cols: number};
type SheetGrid = {readonly gridRows: number; readonly gridCols: number};

/** Grow dimensions without inserting cells or shifting references. The workbook
 * default is a high-water mark; sheet-only growth leaves sibling grids intact. */
export function prepareGridGrowth(current: Readonly<Record<string, SheetGrid>>, defaults: Grid,
  target: string | undefined, requested: Grid, budget: CalculationBudget) {
  if (!isGridSize(requested.rows, requested.cols))
    throw new TypeError("Grid dimensions must be positive integers within worksheet limits (1,048,576 rows and 16,384 columns).");
  const previous = target === undefined ? defaults : {rows: current[target].gridRows, cols: current[target].gridCols};
  if (requested.rows <= previous.rows && requested.cols <= previous.cols) return null;
  const grids: Record<string, SheetGrid> = Object.create(null);
  for (const id of target === undefined ? Object.keys(current) : [target]) {
    budget.charge("maxCellReads", 1);
    const sheet = current[id], gridRows = Math.max(sheet.gridRows, requested.rows), gridCols = Math.max(sheet.gridCols, requested.cols);
    if (gridRows !== sheet.gridRows || gridCols !== sheet.gridCols) {
      budget.charge("maxMaterializedCells", 1);
      grids[id] = {gridRows, gridCols};
    }
  }
  return {grids, defaultGrid: {rows: Math.max(defaults.rows, requested.rows), cols: Math.max(defaults.cols, requested.cols)}};
}
