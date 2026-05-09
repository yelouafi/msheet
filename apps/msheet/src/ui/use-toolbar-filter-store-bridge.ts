import { useCallback } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { useGridFocusReturn } from "./use-grid-focus-return";

type SpreadsheetStoreState = ReturnType<typeof useSpreadsheetStore.getState>;

export interface ToolbarFilterStoreBridge {
  canClearFilters: boolean;
  canCreateFilter: boolean;
  clearRangeFilters: SpreadsheetStoreState["clearRangeFilters"];
  createFilterFromSelection: SpreadsheetStoreState["createRangeFilterFromSelection"];
}

export function useToolbarFilterStoreBridge(): ToolbarFilterStoreBridge {
  const canCreateFilter = useSpreadsheetStore((state) => state.canCreateRangeFilter());
  const createFilterFromSelection = useSpreadsheetStore(
    (state) => state.createRangeFilterFromSelection,
  );
  const canClearFilters = useSpreadsheetStore((state) => state.canClearRangeFilters());
  const clearRangeFilters = useSpreadsheetStore((state) => state.clearRangeFilters);
  const returnFocusToGrid = useGridFocusReturn();
  const clearRangeFiltersAndFocus = useCallback(() => {
    const result = clearRangeFilters();
    if (result) returnFocusToGrid();
    return result;
  }, [clearRangeFilters, returnFocusToGrid]);
  const createFilterFromSelectionAndFocus = useCallback(() => {
    const result = createFilterFromSelection();
    if (result) returnFocusToGrid();
    return result;
  }, [createFilterFromSelection, returnFocusToGrid]);

  return {
    canClearFilters,
    canCreateFilter,
    clearRangeFilters: clearRangeFiltersAndFocus,
    createFilterFromSelection: createFilterFromSelectionAndFocus,
  };
}
