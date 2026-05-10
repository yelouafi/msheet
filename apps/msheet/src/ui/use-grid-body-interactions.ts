import { useCallback, type MouseEvent as ReactMouseEvent, type RefObject } from "react";
import type { GridContextMenuState } from "./grid-context-menu-types";
import type { GridFrameSourceSnapshot } from "./grid-frame-snapshot";
import {
  isWholeColumnSelected,
  isWholeRowSelected,
} from "./grid-header-selection";
import {
  normalizeBounds,
  type CellCoord,
  type SelectionState,
} from "./spreadsheet-ui-session";
import { useGridCellContextMenuStoreBridge } from "./use-grid-cell-context-menu-store-bridge";
import { useGridCellInteractionStoreBridge } from "./use-grid-cell-interaction-store-bridge";

type GetCellFromPoint = (
  clientX: number,
  clientY: number,
  clampToGrid?: boolean,
) => CellCoord | null;

interface UseGridBodyInteractionsOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  rows: number;
  cols: number;
  getCellFromPoint: GetCellFromPoint;
  source: GridFrameSourceSnapshot;
  shouldSuppressDoubleClick?: (event: ReactMouseEvent<HTMLDivElement>) => boolean;
  onCloseContextMenu: () => void;
  onOpenContextMenu: (state: GridContextMenuState) => void;
}

function getCellContextMenuKind(
  selection: SelectionState,
  coord: CellCoord,
  rows: number,
  cols: number,
): GridContextMenuState["kind"] {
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

function isCellSelected(selection: SelectionState, coord: CellCoord): boolean {
  return selection.ranges.some((range) => {
    const bounds = normalizeBounds(range);
    return coord.row >= bounds.topLeft.row
      && coord.row <= bounds.bottomRight.row
      && coord.col >= bounds.topLeft.col
      && coord.col <= bounds.bottomRight.col;
  });
}

export function useGridBodyInteractions({
  gridRef,
  rows,
  cols,
  getCellFromPoint,
  source,
  shouldSuppressDoubleClick,
  onCloseContextMenu,
  onOpenContextMenu,
}: UseGridBodyInteractionsOptions): {
  onDoubleClick: (event: ReactMouseEvent<HTMLDivElement>) => void;
  onContextMenu: (event: ReactMouseEvent<HTMLDivElement>) => void;
} {
  const cellContextMenuStore = useGridCellContextMenuStoreBridge();
  const cellInteractionStore = useGridCellInteractionStoreBridge();
  const selection = source.fillModel.selection;

  const onDoubleClick = useCallback(
    (event: ReactMouseEvent<HTMLDivElement>) => {
      onCloseContextMenu();
      if (shouldSuppressDoubleClick?.(event)) {
        event.preventDefault();
        return;
      }
      const coord = getCellFromPoint(event.clientX, event.clientY);
      if (!coord) return;
      cellInteractionStore.doubleClickCell(coord);
    },
    [cellInteractionStore, getCellFromPoint, onCloseContextMenu, shouldSuppressDoubleClick],
  );

  const onContextMenu = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    const coord = getCellFromPoint(event.clientX, event.clientY);
    if (!coord) return;

    const kind = getCellContextMenuKind(selection, coord, rows, cols);
    if (!cellContextMenuStore.prepareCellContextMenu(
      coord,
      isCellSelected(selection, coord),
    )) return;

    event.preventDefault();
    gridRef.current?.focus();
    onOpenContextMenu({ x: event.clientX, y: event.clientY, kind });
  }, [
    cellContextMenuStore,
    cols,
    getCellFromPoint,
    gridRef,
    onOpenContextMenu,
    rows,
    selection,
  ]);

  return {
    onDoubleClick,
    onContextMenu,
  };
}
