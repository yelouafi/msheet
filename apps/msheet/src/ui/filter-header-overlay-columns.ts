import {
  getCellLayoutRect,
  type GridLayoutMetrics,
} from "./spreadsheet-ui-layout";
import {
  getPaneAdjustedRect,
  type FreezePaneMetrics,
} from "./freeze-pane-layout";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type {
  FilterHeaderModel,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";

export interface FilterHeaderOverlayColumn {
  target: WorksheetFilterTarget;
  targetKey: string;
  col: number;
  left: number;
  top: number;
  width: number;
  height: number;
  headerLabel: string;
  filtered: boolean;
  sorted: boolean;
  sort?: WorksheetFilterSort;
}

export interface FilterHeaderButtonLayout {
  left: number;
  size: number;
  top: number;
}

export function getFilterHeaderOverlayColumns(
  filterHeaderModels: readonly FilterHeaderModel[],
  layout: GridLayoutMetrics,
  viewport: Pick<GridViewportState, "scrollLeft" | "scrollTop">,
  freeze: Pick<FreezePaneMetrics, "height" | "width">,
): FilterHeaderOverlayColumn[] {
  return filterHeaderModels.flatMap((filterHeaderModel) =>
    filterHeaderModel.columns.flatMap((column): FilterHeaderOverlayColumn[] => {
      const rect = getCellLayoutRect(layout, {
        row: filterHeaderModel.bounds.topLeft.row,
        col: column.col,
      });
      if (!rect || rect.width <= 0 || rect.height <= 0) return [];

      const adjustedRect = getPaneAdjustedRect(rect, viewport, freeze);

      return [{
        target: filterHeaderModel.target,
        targetKey: getFilterHeaderTargetKey(filterHeaderModel.target),
        col: column.col,
        left: adjustedRect.left,
        top: adjustedRect.top,
        width: rect.width,
        height: rect.height,
        headerLabel: column.headerLabel,
        filtered: column.filtered,
        sorted: column.sorted,
        ...(column.sort ? { sort: column.sort } : {}),
      }];
    })
  );
}

export function getFilterHeaderTargetKey(target: WorksheetFilterTarget): string {
  return target.kind === "range"
    ? `range:${target.sheetId}`
    : `table:${target.sheetId}:${target.tableId}`;
}

export function getFilterHeaderButtonLayout(
  entry: FilterHeaderOverlayColumn,
): FilterHeaderButtonLayout {
  const size = Math.min(18, Math.max(16, entry.height - 8));

  return {
    size,
    left: Math.max(entry.left + 2, entry.left + entry.width - size - 4),
    top: entry.top + Math.max(2, Math.round((entry.height - size) / 2)),
  };
}
