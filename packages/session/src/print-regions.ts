import {normalizeBounds, type RectBounds} from "@msheet/core/bounds";
import type {Immutable} from "@msheet/core/owned-data";
import type {MergeRegion, WorksheetPrintSettings, WorksheetPrintTitleRange} from "@msheet/core/types";

function indexInRange(index: number, range: WorksheetPrintTitleRange | undefined): boolean {
  return range !== undefined && index >= range.start && index <= range.end;
}

export function coordInPrintRegionOrTitles(
  row: number,
  col: number,
  bounds: RectBounds,
  settings: Immutable<WorksheetPrintSettings>,
): boolean {
  const rowIncluded = (
    row >= bounds.topLeft.row && row <= bounds.bottomRight.row
  ) || indexInRange(row, settings.repeatRows);
  const columnIncluded = (
    col >= bounds.topLeft.col && col <= bounds.bottomRight.col
  ) || indexInRange(col, settings.repeatColumns);
  return rowIncluded && columnIncluded;
}

export function mergeIntersectsPrintRegionOrTitles(
  merge: MergeRegion,
  bounds: RectBounds,
  settings: Immutable<WorksheetPrintSettings>,
): boolean {
  const normalized = normalizeBounds(merge);
  const rowsIntersectRegion = normalized.topLeft.row <= bounds.bottomRight.row
    && normalized.bottomRight.row >= bounds.topLeft.row;
  const columnsIntersectRegion = normalized.topLeft.col <= bounds.bottomRight.col
    && normalized.bottomRight.col >= bounds.topLeft.col;
  const rowsIntersectTitles = settings.repeatRows !== undefined
    && normalized.topLeft.row <= settings.repeatRows.end
    && normalized.bottomRight.row >= settings.repeatRows.start;
  const columnsIntersectTitles = settings.repeatColumns !== undefined
    && normalized.topLeft.col <= settings.repeatColumns.end
    && normalized.bottomRight.col >= settings.repeatColumns.start;
  return (rowsIntersectRegion || rowsIntersectTitles)
    && (columnsIntersectRegion || columnsIntersectTitles);
}

export function mergeHasVisibleAxes(
  merge: MergeRegion,
  hiddenRows: Record<number, boolean> | undefined,
  filteredRows: Record<number, boolean> | undefined,
  hiddenColumns: Record<number, boolean> | undefined,
): boolean {
  const bounds = normalizeBounds(merge);
  let hasVisibleRow = false;
  let hasVisibleColumn = false;
  for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
    if (!hiddenRows?.[row] && !filteredRows?.[row]) {
      hasVisibleRow = true;
      break;
    }
  }
  for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
    if (!hiddenColumns?.[col]) {
      hasVisibleColumn = true;
      break;
    }
  }
  return hasVisibleRow && hasVisibleColumn;
}

