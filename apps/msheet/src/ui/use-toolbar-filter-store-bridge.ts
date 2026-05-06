import { useSpreadsheetStore } from "../store/spreadsheet-store";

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

  return {
    canClearFilters,
    canCreateFilter,
    clearRangeFilters,
    createFilterFromSelection,
  };
}
