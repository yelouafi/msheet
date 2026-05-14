import { useSpreadsheetStore } from "../store/spreadsheet-store";

type SpreadsheetStoreState = ReturnType<typeof useSpreadsheetStore.getState>;

export interface TableTotalRowOverlayStoreBridge {
  setTableColumnTotal: SpreadsheetStoreState["setTableColumnTotal"];
}

export function useTableTotalRowOverlayStoreBridge(): TableTotalRowOverlayStoreBridge {
  const setTableColumnTotal = useSpreadsheetStore((state) => state.setTableColumnTotal);

  return {
    setTableColumnTotal,
  };
}
