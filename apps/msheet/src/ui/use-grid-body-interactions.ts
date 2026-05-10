import { useCallback, type MouseEvent as ReactMouseEvent, type RefObject } from "react";
import type { GridContextMenuState } from "./grid-context-menu-types";
import type { GridFrameSourceSnapshot } from "./grid-frame-snapshot";
import {
  createGridInteractionController,
} from "./spreadsheet-ui-renderer";
import type { CellCoord } from "./spreadsheet-ui-session";
import { useGridCellContextMenuStoreBridge } from "./use-grid-cell-context-menu-store-bridge";
import { useGridCellInteractionStoreBridge } from "./use-grid-cell-interaction-store-bridge";

const gridInteractionController = createGridInteractionController();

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

    const target = gridInteractionController.resolveBodyContextMenuTarget({
      cols,
      coord,
      rows,
      selection,
    });
    if (!cellContextMenuStore.prepareCellContextMenu(
      target.coord,
      target.selected,
    )) return;

    event.preventDefault();
    gridRef.current?.focus();
    onOpenContextMenu({ x: event.clientX, y: event.clientY, kind: target.kind });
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
