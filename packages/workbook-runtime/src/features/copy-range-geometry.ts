import type {RectBounds} from "@msheet/core/bounds";
import type {CellCoord} from "@msheet/core/types";
import type {Immutable} from "../internal/owned-data";
type Grid = {readonly rows: number; readonly cols: number};
export function getCopyRangeGeometry(source: Grid, destination: Grid, bounds: Immutable<RectBounds>, start: Readonly<CellCoord>) {
  const validIndex = (value: number) => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER;
  for (const sheet of [source, destination]) if (![sheet.rows, sheet.cols].every(value => validIndex(value) && value > 0))
    throw new TypeError("Copy requires valid sheet dimensions.");
  const from = bounds.topLeft, through = bounds.bottomRight;
  if (![from.row, from.col, through.row, through.col, start.row, start.col].every(validIndex)
    || from.row > through.row || from.col > through.col || through.row >= source.rows || through.col >= source.cols)
    throw new TypeError("Copy source must be an ordered range inside its worksheet.");
  const end = {row: start.row + through.row - from.row, col: start.col + through.col - from.col};
  if (![end.row, end.col].every(validIndex) || end.row >= destination.rows || end.col >= destination.cols)
    throw new TypeError("Copy destination must fit inside its worksheet.");
  return {from, through, start, end};
}
