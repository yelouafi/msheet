import { useCallback } from "react";
import { redo as redoCommand, undo as undoCommand } from "../store/toolbar-history-model";
import { useGridFocusReturn } from "./use-grid-focus-return";

export interface ToolbarHistoryStoreBridge {
  redo: () => void;
  undo: () => void;
}

export function useToolbarHistoryStoreBridge(): ToolbarHistoryStoreBridge {
  const returnFocusToGrid = useGridFocusReturn();
  const undo = useCallback<ToolbarHistoryStoreBridge["undo"]>(
    () => {
      undoCommand();
      returnFocusToGrid();
    },
    [returnFocusToGrid],
  );
  const redo = useCallback<ToolbarHistoryStoreBridge["redo"]>(
    () => {
      redoCommand();
      returnFocusToGrid();
    },
    [returnFocusToGrid],
  );

  return {
    redo,
    undo,
  };
}
