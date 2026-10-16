import { isCellCoordinate, isGridSize } from "@msheet/core/cell-address";
import type {RectBounds} from "@msheet/core/bounds";
import type {CellCoord} from "@msheet/core/types";
import type {Immutable} from "../internal/owned-data";
type Grid = {readonly rows: number; readonly cols: number};
export function getCopyRangeGeometry(source: Grid, destination: Grid, bounds: Immutable<RectBounds>, start: Readonly<CellCoord>) {
  for (const sheet of [source, destination]) if (!isGridSize(sheet.rows, sheet.cols))
    throw new TypeError("Copy requires valid sheet dimensions.");
  const from = bounds.topLeft, through = bounds.bottomRight;
  if (![from, through, start].every(point => isCellCoordinate(point.row, point.col))
    || from.row > through.row || from.col > through.col || through.row >= source.rows || through.col >= source.cols)
    throw new TypeError("Copy source must be an ordered range inside its worksheet.");
  const end = {row: start.row + through.row - from.row, col: start.col + through.col - from.col};
  if (!isCellCoordinate(end.row, end.col) || end.row >= destination.rows || end.col >= destination.cols)
    throw new TypeError("Copy destination must fit inside its worksheet.");
  return {from, through, start, end};
}
