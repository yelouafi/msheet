import type { RectBounds } from "@msheet/core/bounds";
import type { GridLayoutMetrics } from "./grid-layout";

export interface AxisWindow {
  start: number;
  end: number;
}

export interface GridWindow {
  rowStart: number;
  rowEnd: number;
  colStart: number;
  colEnd: number;
}

export interface LayoutViewport {
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface LayoutOverscan {
  x: number;
  y: number;
}

export function getVisibleAxisWindow(
  boundaries: number[],
  offset: number,
  size: number,
  overscan: number = 0,
): AxisWindow | null {
  const count = boundaries.length - 1;
  if (count <= 0 || size <= 0) return null;

  const total = boundaries[count] ?? 0;
  const startOffset = clampOffset(offset, total);
  const endOffset = clampOffset(offset + size, total);
  const overscannedStart = clampOffset(startOffset - overscan, total);
  const overscannedEnd = clampOffset(endOffset + overscan, total);
  const endProbe = Math.max(overscannedStart, overscannedEnd - 0.001);

  return {
    start: getAxisIndexAtOffset(boundaries, overscannedStart),
    end: getAxisIndexAtOffset(boundaries, endProbe),
  };
}

export function getVisibleGridWindow(
  layout: GridLayoutMetrics,
  viewport: LayoutViewport,
  overscan: number | LayoutOverscan = 0,
): GridWindow | null {
  const resolvedOverscan = normalizeOverscan(overscan);
  const cols = getVisibleAxisWindow(
    layout.columnBoundaries,
    viewport.left,
    viewport.width,
    resolvedOverscan.x,
  );
  const rows = getVisibleAxisWindow(
    layout.rowBoundaries,
    viewport.top,
    viewport.height,
    resolvedOverscan.y,
  );

  if (!cols || !rows) return null;

  return {
    rowStart: rows.start,
    rowEnd: rows.end,
    colStart: cols.start,
    colEnd: cols.end,
  };
}

export function gridWindowToBounds(window: GridWindow): RectBounds {
  return {
    topLeft: { row: window.rowStart, col: window.colStart },
    bottomRight: { row: window.rowEnd, col: window.colEnd },
  };
}

function normalizeOverscan(overscan: number | LayoutOverscan): LayoutOverscan {
  if (typeof overscan === "number") {
    return { x: overscan, y: overscan };
  }

  return overscan;
}

function clampOffset(offset: number, total: number): number {
  if (!Number.isFinite(offset)) return 0;
  return Math.max(0, Math.min(offset, total));
}

function getAxisIndexAtOffset(boundaries: number[], offset: number): number {
  const count = boundaries.length - 1;
  if (count <= 0) return 0;

  if (offset <= 0) return 0;

  const total = boundaries[count] ?? 0;
  if (offset >= total) return count - 1;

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
