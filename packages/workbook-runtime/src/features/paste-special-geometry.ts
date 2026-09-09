import type {CellRange} from "@msheet/core/types";
import type {Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import type {CapturedRangeCopySource} from "../range-copy-source";
export const isPasteSpecialRange = (range: Immutable<CellRange>) => range.sheet === undefined
  && [range.start.row, range.start.col, range.end.row, range.end.col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER - 1)
  && range.start.row <= range.end.row && range.start.col <= range.end.col;

export function preparePasteSpecialSourceGeometry(sources: readonly CapturedRangeCopySource[], budget: CalculationBudget) {
  if (!sources.length || sources.length > 1024) throw new TypeError("Paste Special requires captured source regions.");
  let firstRow = Infinity, firstCol = Infinity, lastRow = 0, lastCol = 0;
  for (let index = 0; index < sources.length; index++) {
    budget.charge("maxCellReads", 1);
    const source = sources[index], range = source.range;
    if (!isPasteSpecialRange(range) || range.end.row >= source.sheet.gridRows || range.end.col >= source.sheet.gridCols
      || source.sheet.id !== sources[0].sheet.id || source.sheet.name !== sources[0].sheet.name
      || source.sheet.gridRows !== sources[0].sheet.gridRows || source.sheet.gridCols !== sources[0].sheet.gridCols)
      throw new TypeError("Paste Special requires consistent captured source regions.");
    for (let other = 0; other < index; other++) {
      budget.charge("maxCellReads", 1);
      const previous = sources[other].range;
      if (range.start.row <= previous.end.row && previous.start.row <= range.end.row
        && range.start.col <= previous.end.col && previous.start.col <= range.end.col)
        throw new TypeError("Paste Special source regions cannot overlap.");
    }
    firstRow = Math.min(firstRow, range.start.row); firstCol = Math.min(firstCol, range.start.col);
    lastRow = Math.max(lastRow, range.end.row); lastCol = Math.max(lastCol, range.end.col);
  }
  return {firstRow, firstCol, lastRow, lastCol};
}
