import {copyAxisMap} from "./copy-axis-map";
import {MAX_COLS} from "@msheet/core/cell-address";
import type {CellRange} from "@msheet/core/types";
import type {Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import type {CapturedRangeCopySource} from "../range-copy-source";
import {isPasteSpecialRange, preparePasteSpecialSourceGeometry} from "./paste-special-geometry";
import {prepareSheetDimensions, type DimensionWrite} from "./sheet-dimensions";

/** Width paste uses one source footprint, ignores row geometry and keeps gaps.
 * Missing overrides in a complete capture restore the destination default. */
export function preparePasteSpecialColumnWidths(sources: readonly CapturedRangeCopySource[],
  current: Readonly<Record<number, number>>, gridCols: number, target: Immutable<CellRange>, budget: CalculationBudget) {
  if (!isPasteSpecialRange(target)) throw new TypeError("Invalid Paste Special destination.");
  const {firstCol, lastCol} = preparePasteSpecialSourceGeometry(sources, budget);
  const requiredCols = target.start.col + lastCol - firstCol + 1;
  if (!Number.isInteger(requiredCols) || requiredCols > MAX_COLS)
    throw new TypeError("Column-width paste exceeds valid worksheet dimensions.");
  const source = sources.length === 1 ? sources[0] : undefined;
  if (source?.axis === "columns" || source?.axis === "sheet") {
    if (source.sheet.columnWidths === undefined) throw new TypeError("Paste Special requires captured column widths.");
    return {columnWidths: copyAxisMap(source.sheet.columnWidths, current, Math.max(gridCols, requiredCols),
      source.range.start.col, source.range.end.col, target.start.col, "column", "dimension", budget), requiredCols};
  }
  const widths = new Map<number, number | null>();
  for (const source of sources) {
    if (source.sheet.columnWidths === undefined) throw new TypeError("Paste Special requires captured column widths.");
    for (let col = source.range.start.col; col <= source.range.end.col; col++) {
      budget.charge("maxCellReads", 1);
      const width = source.sheet.columnWidths[col] ?? null;
      if (widths.has(col)) {
        if (widths.get(col) !== width) throw new TypeError("Captured regions disagree about a column width.");
      } else {budget.charge("maxMaterializedCells", 1); widths.set(col, width);}
    }
  }
  const writes: DimensionWrite[] = [];
  for (const [col, size] of widths) {
    budget.charge("maxMaterializedCells", 1); writes.push({index: target.start.col + col - firstCol, size});
  }
  return {columnWidths: prepareSheetDimensions(current, Math.max(gridCols, requiredCols), "column", writes, budget), requiredCols};
}
