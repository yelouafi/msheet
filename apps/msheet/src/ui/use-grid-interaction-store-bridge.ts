import { useMemo } from "react";
import { isGridCellSelected } from "../store/grid-read-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { GridContextMenuKind } from "./GridContextMenu";
import type { CellCoord, SelectionState } from "./spreadsheet-ui-session";
import {
  isWholeColumnSelected,
  isWholeRowSelected,
} from "./use-grid-header-interactions";

interface EditorSelectionRange {
  end: number;
  start: number;
}

function getCellContextMenuKind(
  selection: SelectionState,
  coord: CellCoord,
  rows: number,
  cols: number,
): GridContextMenuKind {
  const wholeRowSelected = isWholeRowSelected(selection, coord.row, cols);
  const wholeColumnSelected = isWholeColumnSelected(selection, coord.col, rows);

  if (wholeRowSelected && !wholeColumnSelected) {
    return "row";
  }

  if (wholeColumnSelected && !wholeRowSelected) {
    return "column";
  }

  return "cell";
}

export function useGridInteractionStoreBridge() {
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
      pointerDownOnCell: (
        coord: CellCoord,
        shift: boolean,
        additive: boolean,
      ): boolean => {
        useSpreadsheetStore.getState().pointerDownOnCell(coord, shift, additive);
        return useSpreadsheetStore.getState().pointerMode === "formulaRef";
      },
      pointerMoveToCell: (coord: CellCoord) => {
        useSpreadsheetStore.getState().pointerMoveToCell(coord);
      },
      pointerUp: () => {
        useSpreadsheetStore.getState().pointerUp();
      },
      prepareCellContextMenu: (
        coord: CellCoord,
        rows: number,
        cols: number,
      ): GridContextMenuKind | null => {
        const state = useSpreadsheetStore.getState();
        if (state.editingCell || state.isFormulaMode()) {
          return null;
        }

        const kind = getCellContextMenuKind(state.selection, coord, rows, cols);
        if (!isGridCellSelected(coord.row, coord.col)) {
          state.setActiveCell(coord);
        }

        state.focusGrid();
        return kind;
      },
    }),
    [],
  );
}
