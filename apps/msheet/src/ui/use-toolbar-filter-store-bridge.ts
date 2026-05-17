import { useCallback } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  canClearRangeFilters,
  canCreateRangeFilter,
  clearRangeFilters,
  createRangeFilterFromSelection,
} from "../store/toolbar-filter-model";
import { useGridFocusReturn } from "./use-grid-focus-return";

export interface ToolbarFilterStoreBridge {
  canClearFilters: boolean;
  canCreateFilter: boolean;
  clearRangeFilters: () => boolean;
  createFilterFromSelection: () => boolean;
}

export function useToolbarFilterStoreBridge(): ToolbarFilterStoreBridge {
  const canCreateFilter = useSpreadsheetStore(() => canCreateRangeFilter());
  const canClearFilters = useSpreadsheetStore(() => canClearRangeFilters());
  const returnFocusToGrid = useGridFocusReturn();
  const clearRangeFiltersAndFocus = useCallback(() => {
    const result = clearRangeFilters();
    if (result) returnFocusToGrid();
    return result;
  }, [returnFocusToGrid]);
  const createFilterFromSelectionAndFocus = useCallback(() => {
    const result = createRangeFilterFromSelection();
    if (result) returnFocusToGrid();
    return result;
  }, [returnFocusToGrid]);

  return {
    canClearFilters,
    canCreateFilter,
    clearRangeFilters: clearRangeFiltersAndFocus,
    createFilterFromSelection: createFilterFromSelectionAndFocus,
  };
}
