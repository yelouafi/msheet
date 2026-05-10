import type { GridViewportState } from "./layout/grid-viewport-state";
import type {
  GridLayoutMetrics,
  LayoutRect,
} from "./spreadsheet-ui-layout";

export interface FreezePaneState {
  frozenRows: number;
  frozenColumns: number;
}

export interface FreezePaneMetrics extends FreezePaneState {
  height: number;
  width: number;
}

export function normalizeFreezePaneState(
  state: Partial<FreezePaneState> | null | undefined,
  rowCount: number,
  columnCount: number,
): FreezePaneState {
  return {
    frozenRows: normalizeFreezePaneCount(state?.frozenRows ?? 0, rowCount),
    frozenColumns: normalizeFreezePaneCount(state?.frozenColumns ?? 0, columnCount),
  };
}

export function getFreezePaneMetrics(
  layout: GridLayoutMetrics,
  state: FreezePaneState,
): FreezePaneMetrics {
  const frozenRows = normalizeFreezePaneCount(state.frozenRows, Math.max(0, layout.rowBoundaries.length - 1));
  const frozenColumns = normalizeFreezePaneCount(state.frozenColumns, Math.max(0, layout.columnBoundaries.length - 1));

  return {
    frozenRows,
    frozenColumns,
    height: frozenRows > 0 ? layout.rowBoundaries[frozenRows] ?? 0 : 0,
    width: frozenColumns > 0 ? layout.columnBoundaries[frozenColumns] ?? 0 : 0,
  };
}

export function getPaneAdjustedRect(
  rect: LayoutRect,
  viewport: Pick<GridViewportState, "scrollLeft" | "scrollTop">,
  freeze: Pick<FreezePaneMetrics, "height" | "width">,
): LayoutRect {
  const left = isRectInFrozenAxis(rect.left, rect.width, freeze.width)
    ? viewport.scrollLeft + rect.left
    : rect.left;
  const top = isRectInFrozenAxis(rect.top, rect.height, freeze.height)
    ? viewport.scrollTop + rect.top
    : rect.top;

  return {
    ...rect,
    left,
    top,
  };
}

function isRectInFrozenAxis(start: number, size: number, frozenSize: number): boolean {
  if (frozenSize <= 0) return false;
  return start + (size / 2) < frozenSize;
}

export function getPaneAdjustedAxisPosition(
  position: number,
  scrollOffset: number,
  frozenSize: number,
): number {
  return frozenSize > 0 && position < frozenSize
    ? scrollOffset + position
    : position;
}

export function getSheetPointFromSurfacePoint(
  surfaceX: number,
  surfaceY: number,
  viewport: Pick<GridViewportState, "scrollLeft" | "scrollTop">,
  freeze: Pick<FreezePaneMetrics, "height" | "width">,
): { x: number; y: number } {
  return {
    x: surfaceX < freeze.width
      ? surfaceX
      : surfaceX + viewport.scrollLeft,
    y: surfaceY < freeze.height
      ? surfaceY
      : surfaceY + viewport.scrollTop,
  };
}

function normalizeFreezePaneCount(count: number, boundaryCount: number): number {
  if (!Number.isFinite(count)) return 0;
  return Math.max(0, Math.min(Math.floor(count), Math.max(0, boundaryCount - 1)));
}
