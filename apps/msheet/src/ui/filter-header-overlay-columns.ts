import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type {
  GridFilterHeaderButtonSource,
  GridFilterHeaderButtonViewModel,
  GridWindowModel,
} from "./spreadsheet-ui-renderer";
import { createGridFilterHeaderButtonViewModels } from "./spreadsheet-ui-renderer";
import type {
  FilterHeaderModel,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";

export type FilterHeaderOverlayColumn = GridFilterHeaderButtonViewModel<
  WorksheetFilterTarget,
  WorksheetFilterSort
>;

export function getFilterHeaderOverlayColumns(
  filterHeaderModels: readonly FilterHeaderModel[],
  gridWindow: GridWindowModel,
  layout: GridLayoutMetrics,
): FilterHeaderOverlayColumn[] {
  const { renderTransaction } = gridWindow;
  const sources = filterHeaderModels.flatMap((
    filterHeaderModel,
  ): GridFilterHeaderButtonSource<
    WorksheetFilterTarget,
    WorksheetFilterSort
  >[] => {
    const targetKey = getFilterHeaderTargetKey(filterHeaderModel.target);

    return filterHeaderModel.columns.map((column) => ({
      target: filterHeaderModel.target,
      targetKey,
      targetKind: filterHeaderModel.target.kind,
      col: column.col,
      headerRow: filterHeaderModel.bounds.topLeft.row,
      headerLabel: column.headerLabel,
      filtered: column.filtered,
      sorted: column.sorted,
      ...(column.sort !== undefined ? { sort: column.sort } : {}),
    }));
  });

  return createGridFilterHeaderButtonViewModels({
    layout,
    renderTransaction,
    sources,
  });
}

export function getFilterHeaderTargetKey(target: WorksheetFilterTarget): string {
  return target.kind === "range"
    ? `range:${target.sheetId}`
    : `table:${target.sheetId}:${target.tableId}`;
}
