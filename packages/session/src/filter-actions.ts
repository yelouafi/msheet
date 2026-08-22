import type { RectBounds } from "@msheet/core/bounds";
import type {
  SelectionState,
  WorksheetColorTarget,
  WorksheetFilterCriterion,
  WorksheetFilterTarget,
} from "@msheet/core/types";
import type { SpreadsheetEngine } from "@msheet/workbook";
import {
  canCreateRangeFilterFromSelection,
  getCreatableRangeFilterBounds,
  getSelectedCellFilterRequest,
} from "./filter-region";

export interface FilterActionContext {
  engine: SpreadsheetEngine;
  activeSheetId: string;
  selection: SelectionState;
  blocked: boolean;
  withDocumentHistory: (action: () => void) => void;
  withDocumentHistoryResult<T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
}

export function getRangeFilterTarget(context: FilterActionContext): WorksheetFilterTarget {
  return { kind: "range", sheetId: context.activeSheetId };
}

export function canCreateRangeFilter(context: FilterActionContext): boolean {
  return canCreateRangeFilterFromSelection(
    context.engine.getSheet(context.activeSheetId),
    context.selection,
    context.engine.getState().config,
  );
}

export function createRangeFilterFromSelection(context: FilterActionContext): boolean {
  const sheet = context.engine.getSheet(context.activeSheetId);
  const bounds = sheet
    ? getCreatableRangeFilterBounds(sheet, context.selection, context.engine.getState().config)
    : null;
  if (!sheet || !bounds) return false;

  return applyRangeFilter(context, bounds, {});
}

export function canFilterBySelectedCellValue(context: FilterActionContext): boolean {
  const sheet = context.engine.getSheet(context.activeSheetId);
  if (!sheet) return false;
  return !!getSelectedCellFilterRequest(
    sheet,
    context.selection,
    context.engine.getState().config,
  );
}

export function filterBySelectedCellValue(context: FilterActionContext): boolean {
  const sheet = context.engine.getSheet(context.activeSheetId);
  if (!sheet) return false;

  const request = getSelectedCellFilterRequest(
    sheet,
    context.selection,
    context.engine.getState().config,
  );
  if (!request) return false;

  return applyRangeFilter(context, request.bounds, {
    [request.col]: request.criterion,
  });
}

export function applyRangeFilter(
  context: FilterActionContext,
  bounds: RectBounds,
  criteria: Record<number, WorksheetFilterCriterion>,
): boolean {
  return applyFilterTarget(
    context,
    getRangeFilterTarget(context),
    bounds,
    criteria,
  );
}

export function applyFilterTarget(
  context: FilterActionContext,
  target: WorksheetFilterTarget,
  bounds: RectBounds,
  criteria: Record<number, WorksheetFilterCriterion>,
): boolean {
  if (context.blocked) return false;

  let applied = false;
  context.withDocumentHistory(() => {
    applied = context.engine.applyFilterTarget(
      target,
      bounds,
      criteria,
    );
  });

  return applied;
}

export function sortFilterRangeByColumn(
  context: FilterActionContext,
  sortCol: number,
  order: "asc" | "desc" = "asc",
): boolean {
  return sortFilterTargetByColumn(
    context,
    getRangeFilterTarget(context),
    sortCol,
    order,
  );
}

export function sortFilterTargetByColumn(
  context: FilterActionContext,
  target: WorksheetFilterTarget,
  sortCol: number,
  order: "asc" | "desc" = "asc",
): boolean {
  if (context.blocked) return false;

  return context.withDocumentHistoryResult(
    () => context.engine.sortFilterTargetByColumn(
      target,
      sortCol,
      order,
    ),
    Boolean,
  );
}

export function sortRangeByColumn(
  context: FilterActionContext,
  bounds: RectBounds,
  sortCol: number,
  order: "asc" | "desc" = "asc",
): boolean {
  if (context.blocked) return false;

  return context.withDocumentHistoryResult(
    () => context.engine.sortRangeByColumn(
      context.activeSheetId,
      bounds,
      sortCol,
      order,
    ),
    Boolean,
  );
}

export function sortFilterRangeByColor(
  context: FilterActionContext,
  sortCol: number,
  target: WorksheetColorTarget,
  color?: string,
): boolean {
  return sortFilterTargetByColor(
    context,
    getRangeFilterTarget(context),
    sortCol,
    target,
    color,
  );
}

export function sortFilterTargetByColor(
  context: FilterActionContext,
  filterTarget: WorksheetFilterTarget,
  sortCol: number,
  target: WorksheetColorTarget,
  color?: string,
): boolean {
  if (context.blocked) return false;

  return context.withDocumentHistoryResult(
    () => context.engine.sortFilterTargetByColor(
      filterTarget,
      sortCol,
      target,
      color,
    ),
    Boolean,
  );
}

export function sortRangeByColor(
  context: FilterActionContext,
  bounds: RectBounds,
  sortCol: number,
  target: WorksheetColorTarget,
  color?: string,
): boolean {
  if (context.blocked) return false;

  return context.withDocumentHistoryResult(
    () => context.engine.sortRangeByColor(
      context.activeSheetId,
      bounds,
      sortCol,
      target,
      color,
    ),
    Boolean,
  );
}

export function setFilterColumnCriterion(
  context: FilterActionContext,
  col: number,
  criterion: WorksheetFilterCriterion,
): boolean {
  return setFilterTargetColumnCriterion(
    context,
    getRangeFilterTarget(context),
    col,
    criterion,
  );
}

export function setFilterTargetColumnCriterion(
  context: FilterActionContext,
  target: WorksheetFilterTarget,
  col: number,
  criterion: WorksheetFilterCriterion,
): boolean {
  if (context.blocked) return false;

  let updated = false;
  context.withDocumentHistory(() => {
    updated = context.engine.setFilterTargetColumnCriterion(
      target,
      col,
      criterion,
    );
  });

  return updated;
}

export function clearFilterColumn(context: FilterActionContext, col: number): boolean {
  return clearFilterTargetColumn(context, getRangeFilterTarget(context), col);
}

export function clearFilterTargetColumn(
  context: FilterActionContext,
  target: WorksheetFilterTarget,
  col: number,
): boolean {
  if (context.blocked) return false;

  let cleared = false;
  context.withDocumentHistory(() => {
    cleared = context.engine.clearFilterTargetColumnCriterion(target, col);
  });

  return cleared;
}

export function canClearRangeFilters(context: FilterActionContext): boolean {
  const sheet = context.engine.getSheet(context.activeSheetId);
  if (sheet?.filters) return true;

  const hasActiveTableFilters = Object.values(context.engine.getTables()).some((table) =>
    table.sheetId === context.activeSheetId && !!table.filter
  );
  return !hasActiveTableFilters && Object.keys(sheet?.filteredRows ?? {}).length > 0;
}

export function clearRangeFilters(context: FilterActionContext): boolean {
  return clearFilterTarget(context, getRangeFilterTarget(context));
}

export function clearFilterTarget(
  context: FilterActionContext,
  target: WorksheetFilterTarget,
): boolean {
  if (context.blocked) return false;

  let cleared = false;
  context.withDocumentHistory(() => {
    cleared = context.engine.clearFilterTarget(target);
  });

  return cleared;
}

export function reapplyRangeFilters(context: FilterActionContext): boolean {
  return reapplyFilterTarget(context, getRangeFilterTarget(context));
}

export function reapplyFilterTarget(
  context: FilterActionContext,
  target: WorksheetFilterTarget,
): boolean {
  if (context.blocked) return false;
  return context.engine.reapplyFilterTarget(target);
}
