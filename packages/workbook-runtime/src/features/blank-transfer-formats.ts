import type {AxisFormatRun, CellCoord, CellFormat} from "@msheet/core/types";
import type {RectBounds} from "@msheet/core/bounds";
import {readStoredCell, storedCellsInRange} from "../internal/cell-store";
import {equalData} from "../internal/equal-data";
import type {Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import {axisBaseAt, readAuthoredFormat, type AuthoredFormatSource} from "./authored-format-base";
import {settleCellTransferFormat, type CellTransferDestination} from "./cell-transfer-record";

/** Project run boundaries, including periodic fill lanes. A uniformly formatted
 * source axis contributes no repeated boundaries, however long the target. */
function boundaries(source: readonly Immutable<AxisFormatRun>[] | undefined, destination: readonly Immutable<AxisFormatRun>[] | undefined,
  from: number, through: number, start: number, end: number, budget: CalculationBudget) {
  const points = new Set([start, end + 1]), period = through - from + 1;
  for (const run of destination ?? []) {
    budget.charge("maxExpressionSteps", 1);
    if (run.start > start && run.start <= end) points.add(run.start);
    if (run.end >= start && run.end < end) points.add(run.end + 1);
  }
  const local = new Set<number>();
  for (const run of source ?? []) {
    budget.charge("maxExpressionSteps", 1);
    if (run.start > from && run.start <= through) local.add(run.start - from);
    if (run.end >= from && run.end < through) local.add(run.end + 1 - from);
  }
  if (local.size) {
    // The wrap can also change the format; include it only for nonuniform lanes.
    local.add(0);
    for (const offset of local) for (let index = start + offset; index <= end; index += period) {
      budget.charge("maxExpressionSteps", 1); points.add(index);
    }
  }
  return [...points].sort((a, b) => a - b);
}

/** Only differing base rectangles enumerate cells. Equal runs cost boundaries,
 * never their area. Preflight a whole differing rectangle before materializing;
 * stored donors are handled by the ordinary record-transfer participant. */
export function* planBlankTransferFormats(source: AuthoredFormatSource, destination: CellTransferDestination,
  bounds: Immutable<RectBounds>, target: Immutable<RectBounds>, budget: CalculationBudget,
  mapFormat: (format: Immutable<CellFormat> | undefined) => Immutable<CellFormat> | undefined = format => format, transpose = false):
  Generator<{row: number; col: number; format: Immutable<CellFormat> | undefined}, void, unknown> {
  const projected = transpose ? {topLeft: {row: bounds.topLeft.col, col: bounds.topLeft.row}, bottomRight: {row: bounds.bottomRight.col, col: bounds.bottomRight.row}} : bounds;
  const rows = boundaries(transpose ? source.columnFormats : source.rowFormats, destination.rowFormats, projected.topLeft.row, projected.bottomRight.row, target.topLeft.row, target.bottomRight.row, budget);
  const cols = boundaries(transpose ? source.rowFormats : source.columnFormats, destination.columnFormats, projected.topLeft.col, projected.bottomRight.col, target.topLeft.col, target.bottomRight.col, budget);
  const donor = (row: number, col: number): CellCoord => {
    const at = {row: projected.topLeft.row + (row - target.topLeft.row) % (projected.bottomRight.row - projected.topLeft.row + 1),
      col: projected.topLeft.col + (col - target.topLeft.col) % (projected.bottomRight.col - projected.topLeft.col + 1)};
    return transpose ? {row: at.col, col: at.row} : at;
  };
  // Stored destination protection may differ even when both axis bands match.
  // Visit those records separately; equal blank bands still cost no area scan.
  if (destination.protection) for (const [row, col, cell] of storedCellsInRange(destination.cells,
    target.topLeft.row, target.topLeft.col, target.bottomRight.row, target.bottomRight.col, () => budget.charge("maxCellReads", 1))) {
    const from = donor(row, col);
    budget.charge("maxCellReads", 1);
    if (readStoredCell(source.cells, from.row, from.col).present) continue;
    const format = settleCellTransferFormat({sourceBase: mapFormat(axisBaseAt(source, from.row, from.col)),
      destinationAxisBase: axisBaseAt(destination, row, col), destinationBase: readAuthoredFormat(destination, row, col, {present: true, value: cell}),
      destinationProtection: destination.protection});
    budget.charge("maxMaterializedCells", 1); yield {row, col, format};
  }
  // Translation (including a transposed tile) assigns each stored donor to one
  // partition. Build this lazily so equal blank bands never read source cells.
  const singleTile = target.bottomRight.row - target.topLeft.row <= projected.bottomRight.row - projected.topLeft.row
    && target.bottomRight.col - target.topLeft.col <= projected.bottomRight.col - projected.topLeft.col;
  let donorCounts: Map<number, number> | undefined;
  const partitionIndex = (cuts: number[], position: number) => {
    let low = 0, high = cuts.length - 1;
    while (low + 1 < high) {
      budget.charge("maxExpressionSteps", 1);
      const mid = Math.floor((low + high) / 2);
      if (cuts[mid] <= position) low = mid; else high = mid;
    }
    return low;
  };
  const countDonors = () => {
    const counts = new Map<number, number>();
    for (const [row, col] of storedCellsInRange(source.cells, bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row, bounds.bottomRight.col,
      () => budget.charge("maxCellReads", 1))) {
      const toRow = target.topLeft.row + (transpose ? col : row) - projected.topLeft.row;
      const toCol = target.topLeft.col + (transpose ? row : col) - projected.topLeft.col;
      if (toRow > target.bottomRight.row || toCol > target.bottomRight.col) continue;
      const key = partitionIndex(rows, toRow) * (cols.length - 1) + partitionIndex(cols, toCol);
      if (!counts.has(key)) budget.charge("maxMaterializedCells", 1);
      counts.set(key, (counts.get(key) ?? 0) + 1);
    }
    return counts;
  };
  for (let r = 0; r < rows.length - 1; r++) for (let c = 0; c < cols.length - 1; c++) {
    budget.charge("maxExpressionSteps", 1);
    const at = donor(rows[r], cols[c]), sourceBase = mapFormat(axisBaseAt(source, at.row, at.col)), destinationBase = axisBaseAt(destination, rows[r], cols[c]);
    if (equalData(sourceBase, destinationBase)) continue;
    const format = settleCellTransferFormat({sourceBase, destinationAxisBase: destinationBase,
      destinationBase, destinationProtection: destination.protection});
    if (format === undefined) continue;
    // Repeated fill lanes have small sources; count their periodic donors here.
    const repetitions = (position: number, sourceStart: number, sourceEnd: number, targetStart: number, low: number, high: number) => {
      const period = sourceEnd - sourceStart + 1, first = targetStart + position - sourceStart;
      return Math.max(0, Math.floor((high - 1 - first) / period) - Math.ceil((low - first) / period) + 1);
    };
    let blanks = (rows[r + 1] - rows[r]) * (cols[c + 1] - cols[c]);
    if (singleTile) {
      donorCounts ??= countDonors();
      blanks -= donorCounts.get(r * (cols.length - 1) + c) ?? 0;
    } else for (const [row, col] of storedCellsInRange(source.cells, bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row, bounds.bottomRight.col,
      () => budget.charge("maxCellReads", 1))) {
      blanks -= repetitions(transpose ? col : row, projected.topLeft.row, projected.bottomRight.row, target.topLeft.row, rows[r], rows[r + 1])
        * repetitions(transpose ? row : col, projected.topLeft.col, projected.bottomRight.col, target.topLeft.col, cols[c], cols[c + 1]);
    }
    if (!blanks) continue;
    budget.charge("maxMaterializedCells", blanks);
    budget.charge("maxCellReads", (rows[r + 1] - rows[r]) * (cols[c + 1] - cols[c]));
    for (let row = rows[r]; row < rows[r + 1]; row++) for (let col = cols[c]; col < cols[c + 1]; col++) {
      const from = donor(row, col);
      if (readStoredCell(source.cells, from.row, from.col).present) continue;
      if (destination.protection) {
        budget.charge("maxCellReads", 1);
        if (readStoredCell(destination.cells, row, col).present) continue;
      }
      yield {row, col, format};
    }
  }
}
