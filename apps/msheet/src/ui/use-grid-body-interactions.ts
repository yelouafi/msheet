import { useCallback, type MouseEvent as ReactMouseEvent, type RefObject } from "react";
import type { GridContextMenuKind } from "./GridContextMenu";
import type { CellCoord } from "./spreadsheet-ui-session";
import { useGridInteractionStoreBridge } from "./use-grid-interaction-store-bridge";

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
  const gridInteraction = useGridInteractionStoreBridge();

  const onDoubleClick = useCallback(
    (event: ReactMouseEvent<HTMLDivElement>) => {
      onCloseContextMenu();
      const coord = getCellFromPoint(event.clientX, event.clientY);
      if (!coord) return;
      gridInteraction.doubleClickCell(coord);
    },
    [getCellFromPoint, gridInteraction, onCloseContextMenu],
  );

  const onContextMenu = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    const coord = getCellFromPoint(event.clientX, event.clientY);
    if (!coord) return;

    const kind = gridInteraction.prepareCellContextMenu(coord, rows, cols);
    if (!kind) return;

    event.preventDefault();
    gridRef.current?.focus();
    onOpenContextMenu({ x: event.clientX, y: event.clientY, kind });
  }, [cols, getCellFromPoint, gridInteraction, gridRef, onOpenContextMenu, rows]);

  return {
    onDoubleClick,
    onContextMenu,
  };
}
