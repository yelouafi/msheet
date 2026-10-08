import type { CellCoord } from "@msheet/core/types";
import type { BorderEdgeRef, BorderSide } from "@msheet/core/borders";
import { cellBounds, normalizeBounds, type RectBounds } from "@msheet/core/bounds";

export interface LayoutRect {
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface GridLayoutMetrics {
  columnBoundaries: number[];
  rowBoundaries: number[];
  width: number;
  height: number;
}

export interface GridLayoutOptions {
  rows: number;
  cols: number;
  columnWidths?: Record<number, number>;
  rowHeights?: Record<number, number>;
  hiddenColumns?: Record<number, boolean>;
  hiddenRows?: Record<number, boolean>;
  hiddenRowRanges?: readonly {readonly start: number; readonly end: number}[];
  hiddenColumnRanges?: readonly {readonly start: number; readonly end: number}[];
  defaultColumnWidth: number;
  defaultRowHeight: number;
}

export function buildAxisBoundaries(
  count: number,
  sizes: Record<number, number> | undefined,
  hidden: Record<number, boolean> | undefined,
  fallback: number,
  hiddenRanges: readonly {readonly start: number; readonly end: number}[] = [],
): number[] {
  const boundaries = new Array<number>(count + 1);
  boundaries[0] = 0;

  const ranges = [...hiddenRanges].sort((a, b) => a.start - b.start || b.end - a.end);
  let rangeIndex = 0;
  for (let index = 0; index < count; index++) {
    while (rangeIndex < ranges.length && ranges[rangeIndex].end < index) rangeIndex++;
    const inRange = rangeIndex < ranges.length && ranges[rangeIndex].start <= index;
    boundaries[index + 1] = boundaries[index] + (hidden?.[index] || inRange ? 0 : (sizes?.[index] ?? fallback));
  }

  return boundaries;
}

export function buildGridLayoutMetrics(options: GridLayoutOptions): GridLayoutMetrics {
  const columnBoundaries = buildAxisBoundaries(
    options.cols,
    options.columnWidths,
    options.hiddenColumns,
    options.defaultColumnWidth,
    options.hiddenColumnRanges,
  );
  const rowBoundaries = buildAxisBoundaries(
    options.rows,
    options.rowHeights,
    options.hiddenRows,
    options.defaultRowHeight,
    options.hiddenRowRanges,
  );

  return {
    columnBoundaries,
    rowBoundaries,
    width: columnBoundaries[columnBoundaries.length - 1] ?? 0,
    height: rowBoundaries[rowBoundaries.length - 1] ?? 0,
  };
}

export function getCellLayoutRect(
  layout: GridLayoutMetrics,
  coord: CellCoord,
): LayoutRect | null {
  return getBoundsLayoutRect(layout, cellBounds(coord));
}

export function getBoundsLayoutRect(
  layout: GridLayoutMetrics,
  bounds: RectBounds,
): LayoutRect | null {
  const normalized = normalizeBounds(bounds);
  const colCount = layout.columnBoundaries.length - 1;
  const rowCount = layout.rowBoundaries.length - 1;

  if (
    normalized.topLeft.col < 0 ||
    normalized.topLeft.row < 0 ||
    normalized.bottomRight.col >= colCount ||
    normalized.bottomRight.row >= rowCount
  ) {
    return null;
  }

  const left = layout.columnBoundaries[normalized.topLeft.col];
  const right = layout.columnBoundaries[normalized.bottomRight.col + 1];
  const top = layout.rowBoundaries[normalized.topLeft.row];
  const bottom = layout.rowBoundaries[normalized.bottomRight.row + 1];

  if (left === undefined || right === undefined || top === undefined || bottom === undefined) {
    return null;
  }

  return {
    left,
    top,
    width: right - left,
    height: bottom - top,
  };
}

export function expandLayoutRect(rect: LayoutRect, amount: number): LayoutRect {
  return {
    left: rect.left - amount,
    top: rect.top - amount,
    width: rect.width + (amount * 2),
    height: rect.height + (amount * 2),
  };
}

export function getBoundsSideLayoutRect(
  layout: GridLayoutMetrics,
  bounds: RectBounds,
  side: BorderSide,
  strokeWidth: number,
): LayoutRect | null {
  const rect = getBoundsLayoutRect(layout, bounds);
  if (!rect) return null;

  const half = strokeWidth / 2;

  switch (side) {
    case "top":
      return {
        left: rect.left,
        top: rect.top - half,
        width: rect.width,
        height: strokeWidth,
      };
    case "right":
      return {
        left: rect.left + rect.width - half,
        top: rect.top,
        width: strokeWidth,
        height: rect.height,
      };
    case "bottom":
      return {
        left: rect.left,
        top: rect.top + rect.height - half,
        width: rect.width,
        height: strokeWidth,
      };
    case "left":
      return {
        left: rect.left - half,
        top: rect.top,
        width: strokeWidth,
        height: rect.height,
      };
  }
}

export function getBorderEdgeLayoutRect(
  layout: GridLayoutMetrics,
  edge: BorderEdgeRef,
  strokeWidth: number,
): LayoutRect | null {
  const colCount = layout.columnBoundaries.length - 1;
  const rowCount = layout.rowBoundaries.length - 1;
  const half = strokeWidth / 2;

  if (edge.axis === "horizontal") {
    if (edge.line < 0 || edge.line > rowCount || edge.offset < 0 || edge.offset >= colCount) {
      return null;
    }

    const left = layout.columnBoundaries[edge.offset];
    const right = layout.columnBoundaries[edge.offset + 1];
    const top = layout.rowBoundaries[edge.line];

    if (left === undefined || right === undefined || top === undefined) {
      return null;
    }

    return {
      left,
      top: top - half,
      width: right - left,
      height: strokeWidth,
    };
  }

  if (edge.line < 0 || edge.line > colCount || edge.offset < 0 || edge.offset >= rowCount) {
    return null;
  }

  const left = layout.columnBoundaries[edge.line];
  const top = layout.rowBoundaries[edge.offset];
  const bottom = layout.rowBoundaries[edge.offset + 1];

  if (left === undefined || top === undefined || bottom === undefined) {
    return null;
  }

  return {
    left: left - half,
    top,
    width: strokeWidth,
    height: bottom - top,
  };
}

export function getCellAtSheetPoint(
  layout: GridLayoutMetrics,
  x: number,
  y: number,
  clampToGrid: boolean = false,
): CellCoord | null {
  const col = getAxisIndexAtOffset(layout.columnBoundaries, x, clampToGrid);
  const row = getAxisIndexAtOffset(layout.rowBoundaries, y, clampToGrid);

  if (col === null || row === null) return null;

  return { row, col };
}

function getAxisIndexAtOffset(
  boundaries: number[],
  offset: number,
  clampToGrid: boolean,
): number | null {
  const count = boundaries.length - 1;
  if (count <= 0) return null;

  if (offset < 0) {
    return clampToGrid ? 0 : null;
  }

  const total = boundaries[count] ?? 0;
  if (offset >= total) {
    return count - 1;
  }

  let low = 0;
  let high = count;

  while (low < high) {
    const mid = Math.floor((low + high) / 2);
    if ((boundaries[mid] ?? 0) <= offset) {
      low = mid + 1;
    } else {
      high = mid;
    }
  }

  return Math.max(0, low - 1);
}
