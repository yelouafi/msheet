import { gridRenderController } from "./grid-render-controller";
import {
  getCellLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "./spreadsheet-ui-layout";
import type {
  GridWindowModel,
  OverlayPanePlacement,
} from "./spreadsheet-ui-renderer";
import type {
  FilterHeaderModel,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";

export interface FilterHeaderOverlayColumn extends OverlayPanePlacement {
  target: WorksheetFilterTarget;
  targetKey: string;
  col: number;
  buttonRect: LayoutRect;
  headerLabel: string;
  filtered: boolean;
  sorted: boolean;
  sort?: WorksheetFilterSort;
}

export function getFilterHeaderOverlayColumns(
  filterHeaderModels: readonly FilterHeaderModel[],
  gridWindow: GridWindowModel,
  layout: GridLayoutMetrics,
): FilterHeaderOverlayColumn[] {
  const { renderTransaction } = gridWindow;

  return filterHeaderModels.flatMap((filterHeaderModel) =>
    filterHeaderModel.columns.flatMap((column): FilterHeaderOverlayColumn[] => {
      const rect = getCellLayoutRect(layout, {
        row: filterHeaderModel.bounds.topLeft.row,
        col: column.col,
      });
      if (!rect || rect.width <= 0 || rect.height <= 0) return [];

      const size = getFilterHeaderButtonSize(rect.height);
      const buttonModel = gridRenderController.createSheetOverlayButtonModel({
        anchorRect: rect,
        buttonHeight: size,
        buttonWidth: size,
        renderTransaction,
      });
      if (!buttonModel) return [];

      return [{
        ...buttonModel,
        target: filterHeaderModel.target,
        targetKey: getFilterHeaderTargetKey(filterHeaderModel.target),
        col: column.col,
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

function getFilterHeaderButtonSize(cellHeight: number): number {
  return Math.min(18, Math.max(16, cellHeight - 8));
}
