import { useCallback, type MouseEvent as ReactMouseEvent, type RefObject } from "react";
import { isGridCellSelected } from "../store/grid-read-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { GridContextMenuKind } from "./GridContextMenu";
import type { CellCoord, SelectionState } from "./spreadsheet-ui-session";
import {
  isWholeColumnSelected,
  isWholeRowSelected,
} from "./use-grid-header-interactions";

type GetCellFromPoint = (
  clientX: number,
  clientY: number,
  clampToGrid?: boolean,
) => CellCoord | null;

interface GridContextMenuState {
  x: number;
  y: number;
  kind: GridContextMenuKind;
}

interface UseGridBodyInteractionsOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  rows: number;
  cols: number;
  getCellFromPoint: GetCellFromPoint;
  onCloseContextMenu: () => void;
  onOpenContextMenu: (state: GridContextMenuState) => void;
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

export function useGridBodyInteractions({
  gridRef,
  rows,
  cols,
  getCellFromPoint,
  onCloseContextMenu,
  onOpenContextMenu,
}: UseGridBodyInteractionsOptions): {
  onDoubleClick: (event: ReactMouseEvent<HTMLDivElement>) => void;
  onContextMenu: (event: ReactMouseEvent<HTMLDivElement>) => void;
} {
  const onDoubleClick = useCallback(
    (event: ReactMouseEvent<HTMLDivElement>) => {
      onCloseContextMenu();
      const coord = getCellFromPoint(event.clientX, event.clientY);
      if (!coord) return;
      useSpreadsheetStore.getState().doubleClickCell(coord);
    },
    [getCellFromPoint, onCloseContextMenu],
  );

  const onContextMenu = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    const state = useSpreadsheetStore.getState();
    if (state.editingCell || state.isFormulaMode()) {
      return;
    }

    const coord = getCellFromPoint(event.clientX, event.clientY);
    if (!coord) return;

    event.preventDefault();
    const kind = getCellContextMenuKind(state.selection, coord, rows, cols);

    if (!isGridCellSelected(coord.row, coord.col)) {
      state.setActiveCell(coord);
    }

    state.focusGrid();
    gridRef.current?.focus();
    onOpenContextMenu({ x: event.clientX, y: event.clientY, kind });
  }, [cols, getCellFromPoint, gridRef, onOpenContextMenu, rows]);

  return {
    onDoubleClick,
    onContextMenu,
  };
}
