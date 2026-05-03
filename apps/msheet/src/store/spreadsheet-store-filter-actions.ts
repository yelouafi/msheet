import type { SpreadsheetStore } from "./spreadsheet-store-types";
import { session } from "./spreadsheet-runtime";

type SpreadsheetStoreFilterActions = Pick<
  SpreadsheetStore,
  | "getFilterHeaderModel"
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
  | "setFilterColumnCriterion"
  | "clearFilterColumn"
  | "canClearRangeFilters"
  | "clearRangeFilters"
>;

export function createSpreadsheetStoreFilterActions(
  hideClipboardOverlay: () => void,
): SpreadsheetStoreFilterActions {
  return {
    getFilterHeaderModel: (visibleColStart, visibleColEnd, resolveDisplayText) =>
      session.getFilterHeaderModel(visibleColStart, visibleColEnd, resolveDisplayText),
    getFilterHeaderMenuModel: (col, resolveDisplayText, blanksLabel) =>
      session.getFilterHeaderMenuModel(col, resolveDisplayText, blanksLabel),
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
    setFilterColumnCriterion: (col, criterion) => {
      const updated = session.setFilterColumnCriterion(col, criterion);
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
    canClearRangeFilters: () => session.canClearRangeFilters(),
    clearRangeFilters: () => {
      const cleared = session.clearRangeFilters();
      if (cleared) {
        hideClipboardOverlay();
      }
      return cleared;
    },
  };
}
