import { useMemo, type RefObject } from "react";
import type { GridContextMenuRuntimeState } from "./grid-context-menu-types";
import {
  createGridSurfaceBodyController,
  type GridSurfaceBodyController,
} from "./spreadsheet-ui-renderer";
import type { CellCoord, SelectionState } from "./spreadsheet-ui-session";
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
  selection: SelectionState;
  shouldSuppressDoubleClick?: (event: MouseEvent) => boolean;
  onCloseContextMenu: () => void;
  onOpenContextMenu: (state: GridContextMenuRuntimeState) => void;
}

export function useGridBodyInteractions({
  gridRef,
  rows,
  cols,
  getCellFromPoint,
  selection,
  shouldSuppressDoubleClick,
  onCloseContextMenu,
  onOpenContextMenu,
}: UseGridBodyInteractionsOptions): {
  onDoubleClick: (event: MouseEvent) => void;
  onContextMenu: (event: MouseEvent) => void;
} {
  const cellContextMenuStore = useGridCellContextMenuStoreBridge();
  const cellInteractionStore = useGridCellInteractionStoreBridge();

  const bodyController = useMemo<GridSurfaceBodyController<MouseEvent>>(
    () => createGridSurfaceBodyController({
      actions: {
        closeContextMenu: onCloseContextMenu,
        doubleClickCell: cellInteractionStore.doubleClickCell,
        focusGrid: () => {
          gridRef.current?.focus();
        },
        openContextMenu: onOpenContextMenu,
        prepareContextMenu: (target) => cellContextMenuStore.prepareCellContextMenu(
          target.coord,
          target.selected,
        ),
        shouldSuppressDoubleClick,
      },
      cols,
      getCellFromPoint,
      rows,
      selection,
    }),
    [
      cellContextMenuStore,
      cellInteractionStore.doubleClickCell,
      cols,
      getCellFromPoint,
      gridRef,
      onCloseContextMenu,
      onOpenContextMenu,
      rows,
      selection,
      shouldSuppressDoubleClick,
    ],
  );

  return {
    onDoubleClick: bodyController.onDoubleClick,
    onContextMenu: bodyController.onContextMenu,
  };
}
