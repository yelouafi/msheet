import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { CellCoord } from "./spreadsheet-ui-session";

export interface GridPointerEditorSelectionRange {
  end: number;
  start: number;
}

export interface GridPointerDragStartResult {
  editorSelectionRange: GridPointerEditorSelectionRange | null;
  shouldRestoreEditorFocus: boolean;
}

export function useGridPointerStoreBridge() {
  return useMemo(
    () => ({
      beginPointerDrag: (
        coord: CellCoord,
        shift: boolean,
        additive: boolean,
      ): GridPointerDragStartResult => {
        const state = useSpreadsheetStore.getState();
        const editorSelectionRange = state.isFormulaMode()
          ? {
              end: state.editorSelectionEnd,
              start: state.editorSelectionStart,
            }
          : null;

        state.pointerDownOnCell(coord, shift, additive);

        return {
          editorSelectionRange,
          shouldRestoreEditorFocus: useSpreadsheetStore.getState().pointerMode === "formulaRef",
        };
      },
      pointerMoveToCell: (coord: CellCoord) => {
        useSpreadsheetStore.getState().pointerMoveToCell(coord);
      },
      pointerUp: () => {
        useSpreadsheetStore.getState().pointerUp();
      },
    }),
    [],
  );
}
