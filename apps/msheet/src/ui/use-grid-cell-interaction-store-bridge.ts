import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { CellCoord } from "./spreadsheet-ui-session";

interface EditorSelectionRange {
  end: number;
  start: number;
}

export function useGridCellInteractionStoreBridge() {
  return useMemo(
    () => ({
      doubleClickCell: (coord: CellCoord) => {
        useSpreadsheetStore.getState().doubleClickCell(coord);
      },
      getEditorSelectionRange: (): EditorSelectionRange => {
        const { editorSelectionEnd, editorSelectionStart } = useSpreadsheetStore.getState();
        return {
          end: editorSelectionEnd,
          start: editorSelectionStart,
        };
      },
      isFormulaMode: (): boolean => (
        useSpreadsheetStore.getState().isFormulaMode()
      ),
    }),
    [],
  );
}
