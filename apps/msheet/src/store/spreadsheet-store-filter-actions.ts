import type { SpreadsheetStore } from "./spreadsheet-store-types";
import { session } from "./spreadsheet-runtime";

type SpreadsheetStoreFilterActions = Pick<
  SpreadsheetStore,
  | "getFilterHeaderModel"
  | "getFilterHeaderModels"
  | "getFilterHeaderMenuModel"
  | "getFilterConditionOperators"
  | "filterConditionOperatorNeedsValue"
  | "getDefaultFilterConditionValueOperator"
  | "getDefaultFilterMenuSelectedKeys"
  | "getInitialFilterMenuDraftState"
  | "isFilterConditionReady"
  | "buildFilterMenuCriterion"
  | "areFilterCriteriaEqual"
  | "canCreateRangeFilter"
  | "createRangeFilterFromSelection"
  | "canFilterBySelectedCellValue"
  | "filterBySelectedCellValue"
  | "sortFilterRangeByColumn"
  | "sortFilterRangeByColor"
  | "sortFilterTargetByColumn"
  | "sortFilterTargetByColor"
  | "setFilterColumnCriterion"
  | "setFilterTargetColumnCriterion"
  | "clearFilterColumn"
  | "clearFilterTargetColumn"
  | "canClearRangeFilters"
  | "clearRangeFilters"
  | "clearFilterTarget"
>;

export function createSpreadsheetStoreFilterActions(
  hideClipboardOverlay: () => void,
): SpreadsheetStoreFilterActions {
  return {
    getFilterHeaderModel: (visibleColStart, visibleColEnd, resolveDisplayText) =>
      session.getFilterHeaderModel(visibleColStart, visibleColEnd, resolveDisplayText),
    getFilterHeaderModels: (visibleColStart, visibleColEnd, resolveDisplayText) =>
      session.getFilterHeaderModels(visibleColStart, visibleColEnd, resolveDisplayText),
    getFilterHeaderMenuModel: (target, col, resolveDisplayText, blanksLabel) =>
      session.getFilterTargetHeaderMenuModel(target, col, resolveDisplayText, blanksLabel),
    getFilterConditionOperators: (columnValueType) =>
      session.getFilterConditionOperators(columnValueType),
    filterConditionOperatorNeedsValue: (operator) =>
      session.filterConditionOperatorNeedsValue(operator),
    getDefaultFilterConditionValueOperator: (columnValueType) =>
      session.getDefaultFilterConditionValueOperator(columnValueType),
    getDefaultFilterMenuSelectedKeys: (options) =>
      session.getDefaultFilterMenuSelectedKeys(options),
    getInitialFilterMenuDraftState: (options, filterColorOptions, columnValueType, activeCriterion) =>
      session.getInitialFilterMenuDraftState(options, filterColorOptions, columnValueType, activeCriterion),
    isFilterConditionReady: (draft) => session.isFilterConditionReady(draft),
    buildFilterMenuCriterion: (draft, options, filterColorOptions, columnValueType) =>
      session.buildFilterMenuCriterion(draft, options, filterColorOptions, columnValueType),
    areFilterCriteriaEqual: (left, right) =>
      session.areFilterCriteriaEqual(left, right),
    canCreateRangeFilter: () => session.canCreateRangeFilter(),
    createRangeFilterFromSelection: () => {
      const created = session.createRangeFilterFromSelection();
      if (created) {
        hideClipboardOverlay();
      }
      return created;
    },
    canFilterBySelectedCellValue: () => session.canFilterBySelectedCellValue(),
    filterBySelectedCellValue: () => {
      const filtered = session.filterBySelectedCellValue();
      if (filtered) {
        hideClipboardOverlay();
      }
      return filtered;
    },
    sortFilterRangeByColumn: (col, order) => {
      const sorted = session.sortFilterRangeByColumn(col, order);
      if (sorted) {
        hideClipboardOverlay();
      }
      return sorted;
    },
    sortFilterRangeByColor: (col, target, color) => {
      const sorted = session.sortFilterRangeByColor(col, target, color);
      if (sorted) {
        hideClipboardOverlay();
      }
      return sorted;
    },
    sortFilterTargetByColumn: (target, col, order) => {
      const sorted = session.sortFilterTargetByColumn(target, col, order);
      if (sorted) {
        hideClipboardOverlay();
      }
      return sorted;
    },
    sortFilterTargetByColor: (filterTarget, col, target, color) => {
      const sorted = session.sortFilterTargetByColor(filterTarget, col, target, color);
      if (sorted) {
        hideClipboardOverlay();
      }
      return sorted;
    },
    setFilterColumnCriterion: (col, criterion) => {
      const updated = session.setFilterColumnCriterion(col, criterion);
      if (updated) {
        hideClipboardOverlay();
      }
      return updated;
    },
    setFilterTargetColumnCriterion: (target, col, criterion) => {
      const updated = session.setFilterTargetColumnCriterion(target, col, criterion);
      if (updated) {
        hideClipboardOverlay();
      }
      return updated;
    },
    clearFilterColumn: (col) => {
      const cleared = session.clearFilterColumn(col);
      if (cleared) {
        hideClipboardOverlay();
      }
      return cleared;
    },
    clearFilterTargetColumn: (target, col) => {
      const cleared = session.clearFilterTargetColumn(target, col);
      if (cleared) {
        hideClipboardOverlay();
      }
      return cleared;
    },
    canClearRangeFilters: () => session.canClearRangeFilters(),
    clearRangeFilters: () => {
      const cleared = session.clearRangeFilters();
      if (cleared) {
        hideClipboardOverlay();
      }
      return cleared;
    },
    clearFilterTarget: (target) => {
      const cleared = session.clearFilterTarget(target);
      if (cleared) {
        hideClipboardOverlay();
      }
      return cleared;
    },
  };
}
