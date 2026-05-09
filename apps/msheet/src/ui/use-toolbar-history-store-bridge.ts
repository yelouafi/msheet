import { useCallback } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { useGridFocusReturn } from "./use-grid-focus-return";

type SpreadsheetStoreState = ReturnType<typeof useSpreadsheetStore.getState>;

export interface ToolbarHistoryStoreBridge {
  redo: SpreadsheetStoreState["redo"];
  undo: SpreadsheetStoreState["undo"];
}

export function useToolbarHistoryStoreBridge(): ToolbarHistoryStoreBridge {
  const rawUndo = useSpreadsheetStore((state) => state.undo);
  const rawRedo = useSpreadsheetStore((state) => state.redo);
  const returnFocusToGrid = useGridFocusReturn();
  const undo = useCallback<ToolbarHistoryStoreBridge["undo"]>(
    (...args) => {
      const result = rawUndo(...args);
      returnFocusToGrid();
      return result;
    },
    [rawUndo, returnFocusToGrid],
  );
  const redo = useCallback<ToolbarHistoryStoreBridge["redo"]>(
    (...args) => {
      const result = rawRedo(...args);
      returnFocusToGrid();
      return result;
    },
    [rawRedo, returnFocusToGrid],
  );

  return {
    redo,
    undo,
  };
}
