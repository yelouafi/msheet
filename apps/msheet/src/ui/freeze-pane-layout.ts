import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";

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

function normalizeFreezePaneCount(count: number, boundaryCount: number): number {
  if (!Number.isFinite(count)) return 0;
  return Math.max(0, Math.min(Math.floor(count), Math.max(0, boundaryCount - 1)));
}
