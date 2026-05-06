import { useSpreadsheetStore } from "../store/spreadsheet-store";

type SpreadsheetStoreState = ReturnType<typeof useSpreadsheetStore.getState>;

export interface ToolbarHistoryStoreBridge {
  redo: SpreadsheetStoreState["redo"];
  undo: SpreadsheetStoreState["undo"];
}

export function useToolbarHistoryStoreBridge(): ToolbarHistoryStoreBridge {
  const undo = useSpreadsheetStore((state) => state.undo);
  const redo = useSpreadsheetStore((state) => state.redo);

  return {
    redo,
    undo,
  };
}
