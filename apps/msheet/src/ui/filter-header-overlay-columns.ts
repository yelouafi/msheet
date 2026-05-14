import type {
  GridFilterHeaderButtonSource,
  GridFilterHeaderButtonViewModel,
} from "./spreadsheet-ui-renderer";
import type {
  FilterHeaderModel,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";

export type FilterHeaderOverlayColumn = GridFilterHeaderButtonViewModel<
  WorksheetFilterTarget,
  WorksheetFilterSort
>;

export type FilterHeaderOverlaySource = GridFilterHeaderButtonSource<
  WorksheetFilterTarget,
  WorksheetFilterSort
>;

export function getFilterHeaderOverlaySources(
  filterHeaderModels: readonly FilterHeaderModel[],
): FilterHeaderOverlaySource[] {
  return filterHeaderModels.flatMap((
    filterHeaderModel,
  ): FilterHeaderOverlaySource[] => {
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
}

export function getFilterHeaderTargetKey(target: WorksheetFilterTarget): string {
  return target.kind === "range"
    ? `range:${target.sheetId}`
    : `table:${target.sheetId}:${target.tableId}`;
}
