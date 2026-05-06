import { useSpreadsheetStore } from "../store/spreadsheet-store";

type SpreadsheetStoreState = ReturnType<typeof useSpreadsheetStore.getState>;

export interface ToolbarClearStoreBridge {
  clearSelectedAll: SpreadsheetStoreState["clearSelectedAll"];
  clearSelectedCells: SpreadsheetStoreState["clearSelectedCells"];
  clearSelectedFormatting: SpreadsheetStoreState["clearSelectedFormatting"];
}

export function useToolbarClearStoreBridge(): ToolbarClearStoreBridge {
  const clearSelectedCells = useSpreadsheetStore((state) => state.clearSelectedCells);
  const clearSelectedFormatting = useSpreadsheetStore((state) => state.clearSelectedFormatting);
  const clearSelectedAll = useSpreadsheetStore((state) => state.clearSelectedAll);

  return {
    clearSelectedAll,
    clearSelectedCells,
    clearSelectedFormatting,
  };
}
